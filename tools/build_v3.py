"""Construieste Robot SAP v3.xlsm fara Excel.

    python3 build_v3.py <original_v2.xlsm> <vbaProject.bin> <iesire.xlsm> [--preview]

- Datele (Config, Pasi, Log, Rezultate) se iau din fisierul v2 si se muta in formatul v3.
- Aspectul (culori, catalog Config, legenda Pasi, butoane) se CITESTE din
  sursele VBA din ../vba, ca sa nu existe doua versiuni care se pot desincroniza.
- --preview seteaza zone de tiparire (doar pentru randarea PNG de control).
"""
import os, re, sys, zipfile, shutil, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.utils.cell import coordinate_from_string

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import pasi_s4hana
import harta_pt

SRC, VBA_BIN, OUT = sys.argv[1:4]
PREVIEW = '--preview' in sys.argv
VBA = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'vba')

def vba(mod):
    return open(os.path.join(VBA, mod + '.bas'), encoding='utf-8').read()

TEMA, SETARI, FOI, EDITOR, INTERFATA = (vba(m) for m in ('Tema', 'Setari', 'Foi', 'EditorPasi', 'Interfata'))

# ------------------------------------------------------------------ culori si constante din VBA
C = {}
for nume, val in re.findall(r'Public Const (CUL_\w+) As Long = (\d+)', TEMA):
    v = int(val)
    C[nume] = '%02X%02X%02X' % (v & 255, (v >> 8) & 255, (v >> 16) & 255)

def const_num(src, nume):
    return float(re.search(r'Const %s As (?:Single|Long) = ([\d.]+)' % nume, src).group(1))

FONT_UI = re.search(r'FONT_UI As String = "([^"]+)"', TEMA).group(1)
BARA_INALTIME = const_num(TEMA, 'BARA_INALTIME'); BARA_STANGA = const_num(TEMA, 'BARA_STANGA')
BARA_PAS = const_num(TEMA, 'BARA_PAS')
RAND_CAP_CONFIG = int(const_num(SETARI, 'RAND_CAP_CONFIG'))
RAND_CAP_LOG = int(const_num(FOI, 'RAND_CAP_LOG'))
RAND_CAP_REZ = int(const_num(FOI, 'RAND_CAP_REZ'))
RAND_CAP_PASI = int(const_num(EDITOR, 'RAND_CAP_PASI'))
BANNER_H = {1: 34, 2: 20, 3: 6, 4: 30, 5: 6}       # Tema.Banner

# textele butoanelor din Interfata (Private Const TXT_... As String = "...")
TXT = {n: v.replace('""', '"') for n, v in re.findall(r'Private Const (TXT_\w+) As String = "((?:[^"]|"")*)"', INTERFATA)}

def vba_text(expr):
    """'Sym(8962) & "Panou"' -> '⌂ Panou'; constantele TXT_... din Interfata se inlocuiesc cu textul lor"""
    out = ''
    for m in re.finditer(r'Sym\((\d+)\)|"((?:[^"]|"")*)"|\b(TXT_\w+)\b', expr):
        if m.group(1):
            out += chr(int(m.group(1))) + ' '
        elif m.group(3):
            out += TXT[m.group(3)]
        else:
            out += m.group(2).replace('""', '"')
    return out

def corp(src, antet):
    i = src.index(antet)
    ends = [src.index(e, i) for e in ('End Function', 'End Sub') if e in src[i:]]
    return src[i:min(ends)]

def butoane_bara(src, functie):
    body = corp(src, functie)
    lat0 = const_num(src, 'LATIME_BUTON') if 'LATIME_BUTON' in body else 0
    res = []
    # If Tema.ButonBara(ws, ...) Then  sau  Tema.ButonBara ws, ... (apel de Sub, de ex. in Sabloane)
    gasite = list(re.finditer(r'Tema\.ButonBara\(ws, "(\w+)", (.+?), "(\w+\.\w+)", (\d+), ([^,]+), (CUL_\w+), (CUL_\w+)\)', body))
    gasite += list(re.finditer(r'Tema\.ButonBara ws, "(\w+)", (.+?), "(\w+\.\w+)", (\d+), ([^,]+), (CUL_\w+), (CUL_\w+)\s*$', body, re.M))
    for m in sorted(gasite, key=lambda m: m.start()):
        w = m.group(5).strip()
        if re.fullmatch(r'[A-Z_]+', w):              # o constanta a modulului (de ex. LATIME_BUTON_REZ, v3.43)
            lat = const_num(src, w)
        else:
            lat = eval(w.replace('LATIME_BUTON', str(lat0)))
        res.append(dict(nume=m.group(1), text=vba_text(m.group(2)), macro=m.group(3), index=int(m.group(4)),
                        lat=lat, fill=C[m.group(6)], fg=C[m.group(7)]))
    assert res, functie
    return res

# ------------------------------------------------------------------ stiluri
def F(size=10, bold=False, color='TEXT', italic=False, strike=False):
    return Font(name=FONT_UI, size=size, bold=bold, italic=italic, strike=strike, color='FF' + C['CUL_' + color])

def fill(culoare):
    h = C['CUL_' + culoare]
    return PatternFill('solid', start_color='FF' + h, end_color='FF' + h)

def dxf(fundal=None, text=None, bold=False, strike=False):
    f = Font(bold=bold or None, strike=strike or None, color=('FF' + C['CUL_' + text]) if text else None)
    p = PatternFill(bgColor='FF' + C['CUL_' + fundal], fill_type='solid') if fundal else None
    return DifferentialStyle(font=f, fill=p)

def regula(ws, zona, formula, fundal=None, text=None, bold=False, strike=False, stop=True):
    ws.conditional_formatting.add(zona, FormulaRule(formula=[formula], stopIfTrue=stop,
                                                    font=dxf(fundal, text, bold, strike).font,
                                                    fill=dxf(fundal, text, bold, strike).fill))

def subtire(culoare='GRI'):
    s = Side(style='thin', color='FF' + C['CUL_' + culoare])
    return Border(top=s, bottom=s, left=s, right=s)

def banner(ws, ultima_col, titlu, subtitlu):
    for r, h in BANNER_H.items():
        ws.row_dimensions[r].height = h
    for r in (1, 2):
        for c in range(1, ultima_col + 1):
            ws.cell(r, c).fill = fill('NAVY')
            ws.cell(r, c).font = F(color='ALB')
    ws.cell(1, 1, titlu).font = F(18, True, 'ALB')
    ws.cell(1, 1).alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
    ws.cell(2, 1, subtitlu).font = F(9, False, 'ALB')
    ws.cell(2, 1).alignment = Alignment(horizontal='left', vertical='center', indent=1)

def cap_tabel(ws, rand, c1, c2):
    ws.row_dimensions[rand].height = 24
    for c in range(c1, c2 + 1):
        cell = ws.cell(rand, c)
        cell.fill = fill('NAVY'); cell.font = F(10, True, 'ALB')
        cell.alignment = Alignment(horizontal='left', vertical='center')

def lista(valori, prompt=None):
    dv = DataValidation(type='list', formula1='"%s"' % valori, allow_blank=True)
    if prompt:
        dv.prompt = prompt[:255]; dv.showInputMessage = True
    return dv

def numar(prompt=None):
    dv = DataValidation(type='whole', operator='greaterThanOrEqual', formula1='0', allow_blank=True)
    dv.error = 'Aici se scrie un numar intreg (0 sau mai mare).'; dv.showErrorMessage = True
    if prompt:
        dv.prompt = prompt[:255]; dv.showInputMessage = True
    return dv

# ------------------------------------------------------------------ date v2
src = openpyxl.load_workbook(SRC)
cfg_vechi = {}
ws = src['Config']
for r in range(2, ws.max_row + 1):
    k = ws.cell(r, 1).value
    if k:
        v = ws.cell(r, 2).value
        cfg_vechi[str(k).strip()] = '' if v is None else str(v).strip()
# v3.25: Log-ul livrat e gol (cel din v2 era istoric vechi)
log_vechi = []
# v3.35: foaia Rezultate livrata e goala (ca Log-ul): fisierul livrat e mereu curat
rez_vechi = []
pasi = pasi_s4hana.cu_tichet(pasi_s4hana.citeste(SRC))   # blocul Tichet + pasii S4

# ------------------------------------------------------------------ catalog Config (din Setari.bas)
sectiuni = dict(re.findall(r'Public Const (S_\w+) As String = "([^"]+)"', SETARI))
catalog = []
for m in re.finditer(r'^\s+K l, (S_\w+), "([^"]*)", "([^"]*)", "([^"]*)", "((?:[^"]|"")*)"$', SETARI, re.M):
    catalog.append(dict(sec=sectiuni[m.group(1)], cheie=m.group(2), implicit=m.group(3), tip=m.group(4),
                        expl=m.group(5).replace('""', '"')))
descrieri = {sectiuni[s]: d for s, d in re.findall(r'Case (S_\w+): DescriereSectiune = "([^"]*)"', SETARI)}
PROFILE = re.search(r'PROFILE_INITIALE As String = "([^"]+)"', SETARI).group(1).split(';')
# sisteme livrate gata facute, cu pasii lor (tools/pasi_livrate/<SISTEM>.tsv): coloana in Config,
# foaia Pasi_<SISTEM> (cu modulul ei de foaie) si setarile lor. La importul din versiunea veche,
# pasii lor raman (numele ascuns PasiLivrate, vezi Importa.bas).
# v3.10: sistemele se numesc S4 (fost S4HANA) si PT (fost R3_PPT); Importa.bas aduce numele vechi cu cele noi.
LIVRATE = [('PT', 'Sheet6', {'SapTitluContine': 'PPT', 'PauzaTasteMs': 5}),
           # v3.28: POE (SAP POE): upload /RB04/YP3_CMR_DMR_N, VF04, V.21; timpii din inregistrarea din 18.11.2026
           ('POE', 'Sheet9', {'SapTitluContine': 'POE', 'TimeoutSec': 35, 'TimeoutExportSec': 15}),
           # v3.48: EP1 (SAP EP1): facturile Spares cu F-22, F.61; pasii din inregistrarea din 21.11.2026
           # v3.78/v3.83: aprobarea ServiceNow (Initiate Approval) — se configureaza local in Config (coloana EP1)
           ('EP1', 'Sheet10', {'SapTitluContine': 'EP1',
                               'AprobareInternalUser': '', 'AprobareApprover': '',
                               'AprobareComentariu': '',
                               'Dosar3rdPartyHCGB': '',
                               'DosarShare3rdPartyHCGB': ''})]
PROFILE += [p for p, _, _ in LIVRATE]
assert catalog and len(descrieri) == len(set(c['sec'] for c in catalog))

# valori noi in Comun, peste cele din v2. PauzaPasMs ramane 1000 (calibrat de tine; 200 a pierdut un F3).
VALORI_NOI = {'PauzaPasMs': '1000', 'PauzaTasteMs': '10', 'CaleFisier': '',
              # v3.46: fara confirmari, pe tichete (setarile utilizatorului din v3.45)
              'ConfirmaFactura': 'NU', 'ConfirmaTichet': 'NU', 'ModProcesare': 'TICHETE',
              'SistemActiv': '',   # gol pana alege formularul
              # v3.80: listele urmarite de SENTRY MODE (se configureaza local in Config)
              'SentryListe': ''}
cfg_vechi.update(VALORI_NOI)

# valori pe sistem (suprascrieri). PHL = SID-ul sistemului S4 din titlurile ferestrelor (Log).
SUPRASCRIERI = {('SapTitluContine', 'S4'): 'PHL'}
for _p, _, _setari in LIVRATE:
    for _k, _v in _setari.items():
        SUPRASCRIERI[(_k, _p)] = _v

# ------------------------------------------------------------------ registrul nou
wb = openpyxl.load_workbook(SRC, keep_vba=True)
for s in list(wb.worksheets):
    wb.remove(s)
foi = {}
# Harta_PT (v3.10): harta ecranelor SAP ale sistemului PT, langa pasii lui (tools/harta_pt.py; modulul vba/Sheet7.cls)
for nume, cod in ([('Panou', 'Sheet1'), ('Config', 'Sheet2'), ('Pasi_S4', 'Sheet5')] +
                  [('Pasi_' + p, c) for p, c, _ in LIVRATE] + [('Harta_PT', 'Sheet7'), ('Sabloane', 'Sheet8'),
                                                               ('Log', 'Sheet3'), ('Rezultate', 'Sheet4')]):
    w = wb.create_sheet(nume)
    w.sheet_properties.codeName = cod
    w.sheet_view.showGridLines = False
    foi[nume] = w

LATIMI = {}       # foaie -> {col: latime}
INALTIMI = {}     # foaie -> {rand: inaltime}
FORME = {}        # foaie -> lista de forme

def latimi(ws, d):
    LATIMI[ws.title] = d
    for c, w in d.items():
        ws.column_dimensions[get_column_letter(c)].width = w

def inaltimi(ws):
    INALTIMI[ws.title] = {r: d.height for r, d in ws.row_dimensions.items() if d.height}

def font_foaie(ws, ultim_rand, ultima_col, size=10):
    for r in range(1, ultim_rand + 1):
        for c in range(1, ultima_col + 1):
            ws.cell(r, c).font = F(size)

# ================================================================== CONFIG
ws = foi['Config']
cexp = 2 + len(PROFILE) + 1
for r in range(1, 60):
    for c in range(1, cexp + 1):
        ws.cell(r, c).font = F(10)
banner(ws, cexp, 'CONFIGURARE', 'Comun = valoarea pentru toate sistemele. Ce scrii in coloana unui sistem inlocuieste Comun '
       'doar pentru acel sistem (celula devine galbena). Gol = se foloseste Comun.')
antet = ['Cheie', 'Comun'] + PROFILE + ['Explicatie']
for i, t in enumerate(antet, 1):
    ws.cell(RAND_CAP_CONFIG, i, t)
cap_tabel(ws, RAND_CAP_CONFIG, 1, cexp)
r = RAND_CAP_CONFIG
sec = None
scrise = set()
dv_danu = lista('DA,NU'); dv_num = numar(); dv_liste = {}
for it in catalog:
    if it['sec'] != sec:
        sec = it['sec']; r += 1
        ws.row_dimensions[r].height = 26
        ws.cell(r, 1, '■  ' + sec)
        ws.cell(r, cexp, descrieri[sec])
        for c in range(1, cexp + 1):
            ws.cell(r, c).fill = fill('ACCENT_DESCHIS')
            ws.cell(r, c).font = F(10, True, 'NAVY')
            ws.cell(r, c).alignment = Alignment(vertical='center', indent=1 if c == 1 else 0)
        ws.cell(r, cexp).font = F(9, False, 'SLATE')
    r += 1
    ws.row_dimensions[r].height = 21
    k = it['cheie']; scrise.add(k)
    ws.cell(r, 1, k).font = F(10, True)
    numar_ = it['tip'] == 'NUM'
    v = cfg_vechi.get(k, it['implicit'])
    ws.cell(r, 2, int(v) if numar_ and str(v).isdigit() else v)
    for j, p in enumerate(PROFILE):
        ws.cell(r, 3 + j, SUPRASCRIERI.get((k, p), ''))
    ws.cell(r, cexp, it['expl']).font = F(9, False, 'SLATE')
    for c in range(2, cexp):
        ws.cell(r, c).border = subtire()
        ws.cell(r, c).number_format = 'General' if numar_ else '@'   # numerele nu pot fi text (validarea)
    ws.cell(r, 2).fill = fill('CARD')
    for c in range(1, cexp + 1):
        ws.cell(r, c).alignment = Alignment(vertical='center', indent=1 if c in (1, cexp) else 0)
    zona = '%s%d:%s%d' % ('B', r, get_column_letter(cexp - 1), r)
    if it['tip'] == 'DANU':
        dv_danu.add(zona)
    elif it['tip'] == 'NUM':
        dv_num.add(zona)
    elif it['tip'].startswith('LISTA:'):
        dv_liste.setdefault(it['tip'][6:], lista(it['tip'][6:])).add(zona)
# v3.79 (N9): cheile v2 nefolosite nu mai intra in Config (inainte: "Cheie din versiunea veche, nefolosita de robot.")
CHEI_SCOASE = {'PasCuPas', 'MarimeCalup'}
for k, v in cfg_vechi.items():
    if k not in scrise and k not in CHEI_SCOASE:
        r += 1
        ws.cell(r, 1, k).font = F(10, True); ws.cell(r, 2, v)
        ws.cell(r, cexp, 'Cheie din versiunea veche, nefolosita de robot.').font = F(9, False, 'SLATE')
ultim_cfg = r
for dv in [dv_danu, dv_num] + list(dv_liste.values()):
    ws.add_data_validation(dv)
regula(ws, 'C%d:%s%d' % (RAND_CAP_CONFIG + 1, get_column_letter(cexp - 1), ultim_cfg),
       'LEN(C%d)>0' % (RAND_CAP_CONFIG + 1), 'FUNDAL_AMBRA', 'AMBRA_TEXT', bold=True, stop=False)
latimi(ws, {1: 24, 2: 26, **{3 + j: 22 for j in range(len(PROFILE))}, cexp: 100})
ws.freeze_panes = 'B%d' % (RAND_CAP_CONFIG + 1)
ws.sheet_properties.tabColor = 'FF' + C['CUL_SLATE']
inaltimi(ws)
FORME['Config'] = ('bara', butoane_bara(FOI, 'Private Function ButoaneConfig'))

# ================================================================== PASI
legenda = [x.replace('""', '"') for x in re.findall(r'"((?:[^"]|"")*)"', corp(EDITOR, 'Public Function TextLegenda'))]
titluri = ['Nr', 'Activ', 'Bloc', 'Fereastra', 'Titlu contine', 'Actiune', 'Valoare', 'Creeaza', 'Timeout sec', 'Observatii']
assert len(legenda) == 5, legenda

def foaie_pasi(ws, profil, randuri):
    n = len(randuri)
    ultim = RAND_CAP_PASI + n
    font_foaie(ws, ultim, 10)
    banner(ws, 10, 'PASI  -  ' + profil, 'Pasii robotului pentru sistemul %s. Modifici direct in tabel; butoanele de mai sus '
           'adauga, muta si verifica pasii. Sistemul activ se alege din Panou.' % profil)
    for i, t in enumerate(legenda):
        rr = 6 + i
        ws.row_dimensions[rr].height = 17
        ws.cell(rr, 1, t).font = F(9, False, 'SLATE')
        ws.cell(rr, 1).alignment = Alignment(vertical='center', indent=1)
        for c in range(1, 11):
            ws.cell(rr, c).fill = fill('CARD')
    ws.row_dimensions[11].height = 8
    for i, t in enumerate(titluri, 1):
        ws.cell(RAND_CAP_PASI, i, t)
    cap_tabel(ws, RAND_CAP_PASI, 1, 10)
    for i, p in enumerate(randuri, 1):
        rr = RAND_CAP_PASI + i
        vals = [i, p['activ'], p['bloc'], p['fer'], p['titlu'], p['act'], p['val'], p['creeaza'],
                int(p['timeout']) if p['timeout'].isdigit() else (p['timeout'] or None), p['obs']]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(rr, c, v if v != '' else None)
            cell.font = F(10)
            cell.alignment = Alignment(vertical='center', horizontal='center' if c in (1, 2) else None)
        ws.cell(rr, 7).number_format = '@'
    ref = 'A%d:J%d' % (RAND_CAP_PASI, ultim)
    t = Table(displayName='tblPasi_' + profil, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=False, showColumnStripes=False)
    ws.add_table(t)
    a, b = RAND_CAP_PASI + 1, ultim
    for col, dv in [('B', lista('DA,NU', 'DA = ruleaza, NU = sare pasul')),
                    ('D', lista('SAP,POPUP,WEB,-', 'SAP = ecran principal, POPUP = fereastra mica, WEB = pagina din browser, - = fara fereastra')),
                    ('F', lista(re.search(r'ACTIUNI As String = "([^"]+)"', EDITOR).group(1),
                                'ASTEAPTA_SCHIMBARE = asteapta cat lucreaza SAP (in loc de PAUZA)')),
                    ('H', lista('COMANDA,FACTURA', 'Gol, sau COMANDA / FACTURA daca pasul salveaza documente in SAP')),
                    ('I', numar('Gol = TimeoutSec din Config'))]:
        dv.add('%s%d:%s%d' % (col, a, col, b)); ws.add_data_validation(dv)
    z = 'B%d:J%d' % (a, b)
    regula(ws, z, '$B%d="NU"' % a, 'FUNDAL_GRI', 'SLATE', strike=True)
    regula(ws, z, '$H%d<>""' % a, 'FUNDAL_ROSU', 'ROSU_TEXT', bold=True)
    regula(ws, z, '$F%d="EXPORT"' % a, 'FUNDAL_VERDE', 'VERDE_TEXT')
    regula(ws, z, 'OR($F{0}="TEXT",$F{0}="CLIPBOARD")'.format(a), 'FUNDAL_ALBASTRU', 'ALBASTRU_TEXT')
    regula(ws, z, 'OR($F{0}="PAUZA",$F{0}="ASTEAPTA_SCHIMBARE")'.format(a), 'FUNDAL_GRI', 'SLATE')
    latimi(ws, {1: 5, 2: 7, 3: 18, 4: 10, 5: 32, 6: 22, 7: 44, 8: 11, 9: 12, 10: 70})
    ws.freeze_panes = 'A%d' % (RAND_CAP_PASI + 1)
    ws.sheet_properties.tabColor = 'FF' + C['CUL_ACCENT']
    inaltimi(ws)
    FORME[ws.title] = ('bara', butoane_bara(EDITOR, 'Public Function ButoanePasi'))

foaie_pasi(foi['Pasi_S4'], 'S4', pasi)
# Sistemul R3 (copia pasilor S4HANA, "de confirmat") a fost scos in v3.9: sistemul R3 real este PT (fost R3_PPT).

import csv
PASI_LIVRATI = {}
for profil, _, _ in LIVRATE:
    cale = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'pasi_livrate', profil + '.tsv')
    randuri = []
    for r in list(csv.reader(open(cale, encoding='utf-8'), delimiter='\t'))[1:]:
        r = (r + [''] * 10)[:10]
        randuri.append(dict(nr=int(r[0]), activ=r[1], bloc=r[2], fer=r[3], titlu=r[4], act=r[5], val=r[6],
                            creeaza=r[7], timeout=r[8], obs=r[9]))
    randuri = pasi_s4hana.cu_tichet(randuri)       # acelasi bloc Tichet ca la S4, in fata
    PASI_LIVRATI[profil] = randuri
    foaie_pasi(foi['Pasi_' + profil], profil, randuri)
    if profil == 'PT':
        harta_pt.deseneaza(foi['Harta_PT'], randuri, FONT_UI, lambda nr: RAND_CAP_PASI + nr, 'Pasi_PT')
from openpyxl.workbook.defined_name import DefinedName
wb.defined_names['PasiLivrate'] = DefinedName('PasiLivrate', hidden=True, attr_text='"%s"' % ';'.join(p for p, _, _ in LIVRATE))

# ================================================================== SABLOANE (formularele livrate)
# Formularul PPT (foaia Einzelbeauftragung) e livrat invatat si legat de sistemul PT: un template PT ales de
# mana sau descarcat din tichet trece singur pe PT, si pe un registru nou (fara import). La Importa, formularele
# invatate de utilizator vin din fisierul vechi, iar cele livrate pe care nu le are raman (Importa.bas).
SABLOANE_SRC = vba('Sabloane')
ws = foi['Sabloane']
RAND_CAP_SAB = int(const_num(SABLOANE_SRC, 'RAND_CAP_SAB'))
banner(ws, 8, 'SABLOANE  -  formularele de intrare invatate',
       'Robotul recunoaste un formular dupa ETICHETE si citeste CAMPURILE lui. In pasi: {F:Nume} sau {F:Nume|forma}. '
       'SABLON = formularul si sistemul cu pasii lui. Numele campurilor se pot corecta (inainte de inregistrare).')
latimi(ws, {1: 16, 2: 10, 3: 18, 4: 8, 5: 42, 6: 34, 7: 14, 8: 60})
for i, t in enumerate(['Sablon', 'Tip', 'Foaie', 'Celula', 'Nume', 'Valoare exemplu', 'Sistem', 'Observatii'], 1):
    ws.cell(RAND_CAP_SAB, i, t)
cap_tabel(ws, RAND_CAP_SAB, 1, 8)
import glob
r = RAND_CAP_SAB
for cale in sorted(glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sabloane_livrate', '*.tsv'))):
    for linie in list(open(cale, encoding='utf-8'))[1:]:
        val = (linie.rstrip('\n').split('\t') + [''] * 8)[:8]
        if not val[0]:
            continue
        r += 1
        for c, v in enumerate(val, 1):
            cell = ws.cell(r, c, v if v else None)
            cell.font = F(9); cell.number_format = '@'
            cell.alignment = Alignment(vertical='top')
SABLOANE_RANDURI = r - RAND_CAP_SAB
z = 'A%d:H%d' % (RAND_CAP_SAB + 1, 1048576)
regula(ws, z, '$B%d="SABLON"' % (RAND_CAP_SAB + 1), 'FUNDAL_ALBASTRU', 'NAVY', bold=True)
regula(ws, z, '$B%d="ETICHETA"' % (RAND_CAP_SAB + 1), None, 'SLATE')
ws.freeze_panes = 'A%d' % (RAND_CAP_SAB + 1)
ws.sheet_properties.tabColor = 'FF' + C['CUL_SLATE']
inaltimi(ws)
FORME['Sabloane'] = ('bara', butoane_bara(SABLOANE_SRC, 'Private Sub FormateazaFoaie'))

# ================================================================== LOG
ws = foi['Log']
banner(ws, 7, 'JURNAL', 'Fiecare pas al robotului si fiecare fereastra notata de Diagnostic. Randurile noi apar jos. '
       'Verde = start, albastru = sfarsit, rosu = oprit cu eroare, gri = Diagnostic.')
for i, t in enumerate(['Ora', 'Sistem', 'Clasa fereastra', 'Titlu fereastra', 'Pas', 'Taste', 'Mesaj'], 1):
    ws.cell(RAND_CAP_LOG, i, t)
cap_tabel(ws, RAND_CAP_LOG, 1, 7)
r = RAND_CAP_LOG
for ora, clasa, titlu, pas, taste, mesaj in log_vechi:
    r += 1
    if not pas and (clasa or titlu):
        pas, sistem = 'Diagnostic', ''          # randuri scrise de Diagnostic v2
    else:
        sistem = 'S4' if pas else ''            # v2 rula doar pe S4 (fost S4HANA)
    vals = [ora, sistem, clasa, titlu, pas, taste, mesaj]
    for c, v in enumerate(vals, 1):
        cell = ws.cell(r, c, v if v not in ('', None) else None)
        cell.font = F(9)
        cell.number_format = 'dd.mm.yyyy hh:mm:ss' if c == 1 else '@'
ws.auto_filter.ref = 'A%d:G%d' % (RAND_CAP_LOG, max(r, RAND_CAP_LOG + 1))
z = 'A%d:G%d' % (RAND_CAP_LOG + 1, 1048576)
a = RAND_CAP_LOG + 1
regula(ws, z, 'LEFT($G%d,6)="OPRIT:"' % a, 'FUNDAL_ROSU', 'ROSU_TEXT')
regula(ws, z, 'LEFT($G%d,6)="START."' % a, 'FUNDAL_VERDE', 'VERDE_TEXT', bold=True)
regula(ws, z, 'LEFT($G%d,8)="SFARSIT."' % a, 'FUNDAL_ALBASTRU', 'ALBASTRU_TEXT', bold=True)
regula(ws, z, '$E%d="Diagnostic"' % a, None, 'SLATE')
latimi(ws, {1: 20, 2: 10, 3: 24, 4: 42, 5: 12, 6: 26, 7: 110})
ws.freeze_panes = 'A%d' % (RAND_CAP_LOG + 1)
ws.sheet_properties.tabColor = 'FF' + C['CUL_SLATE']
ultim_log = r
inaltimi(ws)
FORME['Log'] = ('bara', butoane_bara(FOI, 'Private Function ButoaneLog'))

# ================================================================== REZULTATE (v3.43: vederile Rezumat / Jurnal)
# Latimile, capul rezumatului si textele se citesc din Foi.bas (Foi.FormateazaRezultate). Fisierul livrat are ambele
# blocuri vizibile: la prima deschidere VBA trece pe vederea Rezumat (Foi.AsiguraRezultate); coloanele nu se ascund
# aici, fiindca butoanele (forme ancorate pe celule) s-ar strange la latime 0 peste coloanele ascunse.
ws = foi['Rezultate']
REZ_COL = int(const_num(FOI, 'REZUMAT_COL'))
LAT_JURNAL = [float(x) for x in re.search(r'LATIMI_JURNAL As String = "([^"]+)"', FOI).group(1).split(',')]
LAT_REZUMAT = [float(x) for x in re.search(r'LATIMI_REZUMAT As String = "([^"]+)"', FOI).group(1).split(',')]
CAP_REZUMAT = re.findall(r'"([^"]*)"', re.search(r'CapRezumat = Array\(([^)]*)\)', FOI).group(1))
REZ_MAX = int(const_num(FOI, 'REZUMAT_MAX'))
TXT_REZ_JURNAL = re.search(r'TXT_REZ_JURNAL As String = "([^"]+)"', FOI).group(1)
rez_ultima = REZ_COL + len(CAP_REZUMAT) - 1
banner(ws, rez_ultima, 'REZULTATE', TXT_REZ_JURNAL)
ws.cell(1, REZ_COL, 'REZULTATE').font = F(18, True, 'ALB')
ws.cell(1, REZ_COL).alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
ws.cell(2, REZ_COL, 'Ultimele %d de rezultate.   Azi: 0 comenzi \u00b7 0 facturi \u00b7 0 de verificat'
        % REZ_MAX).font = F(9, False, 'ALB')
ws.cell(2, REZ_COL).alignment = Alignment(horizontal='left', vertical='center', indent=1)
for i, t in enumerate(['Ora', 'Sistem', 'Fisier de intrare', 'Tip', 'Numar / mesaj', 'Tichet'], 1):
    ws.cell(RAND_CAP_REZ, i, t)
cap_tabel(ws, RAND_CAP_REZ, 1, 6)
for i, t in enumerate(CAP_REZUMAT, REZ_COL):
    ws.cell(RAND_CAP_REZ, i, t)
cap_tabel(ws, RAND_CAP_REZ, REZ_COL, rez_ultima)
r = RAND_CAP_REZ                 # foaia livrata e goala (rez_vechi = [] din v3.35)
# randurile pe care le va scrie robotul: Ora scurta, textul ramane text (zerourile din fata), calea aliniata la dreapta
# (intr-o coloana ingusta se vede numele fisierului), mesajul pe un rand
for rr in range(r + 1, r + 2001):
    ws.cell(rr, 1).number_format = 'dd.mm.yy hh:mm'
    for c in range(2, 6):
        ws.cell(rr, c).number_format = '@'
    ws.cell(rr, 3).alignment = Alignment(horizontal='right', vertical='top')
    ws.cell(rr, 5).alignment = Alignment(horizontal='left', vertical='top', wrap_text=False)
for rr in range(RAND_CAP_REZ + 1, RAND_CAP_REZ + REZ_MAX + 1):
    for c in range(REZ_COL, rez_ultima + 1):
        ws.cell(rr, c).fill = fill('FUNDAL_ALBASTRU' if c == REZ_COL + 2 else 'CARD')
    ws.cell(rr, REZ_COL).font = F(9, True, 'NAVY')
    ws.cell(rr, REZ_COL + 2).font = F(9, False, 'ALBASTRU_TEXT')
ws.auto_filter.ref = 'A%d:F%d' % (RAND_CAP_REZ, max(r, RAND_CAP_REZ + 1))
z = 'A%d:F%d' % (RAND_CAP_REZ + 1, 1048576)
a = RAND_CAP_REZ + 1
regula(ws, z, '$D%d="DE VERIFICAT"' % a, 'FUNDAL_ROSU', 'ROSU_TEXT', bold=True)
regula(ws, z, '$D%d="FACTURA"' % a, None, 'ALBASTRU_TEXT')
regula(ws, z, '$D%d="COMANDA"' % a, None, 'VERDE_TEXT')
lat_rez = {i: w for i, w in enumerate(LAT_JURNAL, 1)}
lat_rez.update({i: w for i, w in enumerate(LAT_REZUMAT, REZ_COL)})
latimi(ws, lat_rez)
ws.freeze_panes = 'A%d' % (RAND_CAP_REZ + 1)
ws.sheet_properties.tabColor = 'FF' + C['CUL_VERDE']
ultim_rez = r
inaltimi(ws)
FORME['Rezultate'] = ('bara', butoane_bara(FOI, 'Private Function ButoaneRezultate'))

# ================================================================== PANOU: doar ecranul "Enable Content"
# Panoul "Pupitru" (v3.42) il deseneaza VBA la prima deschidere: H1 e gol, deci markerul lipseste si
# Interfata.Asigura cheama Pupitru.Deseneaza. Cu macro-urile oprite utilizatorul vede doar acest ecran.
ws = foi['Panou']
ws.sheet_view.showRowColHeaders = False
ws.sheet_view.zoomScale = 100
ws.sheet_properties.tabColor = 'FF' + C['CUL_ACCENT']
PP = {n: '%02X%02X%02X' % (int(v) & 255, (int(v) >> 8) & 255, (int(v) >> 16) & 255)
      for n, v in re.findall(r'Public Const (PP_\w+) As Long = (\d+)', TEMA)}
fundal_pp = PatternFill('solid', start_color='FF' + PP['PP_FUNDAL'], end_color='FF' + PP['PP_FUNDAL'])
for r in range(1, 61):
    for c in range(1, 27):
        ws.cell(r, c).fill = fundal_pp
ws['B2'] = 'ROBOT SAP'
ws['B2'].font = Font(name=FONT_UI, size=20, bold=True, color='FFFFFFFF')
ws['B4'] = 'Apasa Enable Content (Activeaza continutul) ca sa porneasca Panoul.'
ws['B4'].font = Font(name=FONT_UI, size=11, color='FF' + PP['PP_TEXT2'])
ws.row_dimensions[2].height = 30
inaltimi(ws)

# ------------------------------------------------------------------ previzualizare (zone de tiparire)
if PREVIEW:
    for w, zona in [('Panou', 'A1:H48'), ('Config', 'A1:%s%d' % (get_column_letter(cexp), ultim_cfg)),
                    ('Pasi_S4', 'A1:J45'), ('Pasi_PT', 'A1:J45'), ('Harta_PT', 'A1:CF120'), ('Log', 'A1:G50'), ('Rezultate', 'G1:N31')]:
        s = foi[w]
        s.print_area = zona
        s.page_setup.orientation = 'landscape'
        s.sheet_properties.pageSetUpPr.fitToPage = True
        s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 1 if w == 'Panou' else 0
else:
    s = foi['Panou']
    s.print_area = 'A1:H48'; s.page_setup.orientation = 'portrait'
    s.sheet_properties.pageSetUpPr.fitToPage = True; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 1

# proprietatile fisierului: autor si copyright (se vad in Fisier -> Informatii)
from openpyxl.packaging.custom import StringProperty, CustomPropertyList
wb.properties.creator = 'Iulian Petcu'
wb.properties.lastModifiedBy = 'Iulian Petcu'
wb.properties.title = 'Robot SAP'
wb.properties.subject = 'Automatizare SAP - cod proprietar'
wb.properties.keywords = '© 2026 Iulian Petcu; cod proprietar; drept de autor; Robot SAP'
wb.properties.category = 'Proprietar'
wb.properties.description = ('Robot SAP. © 2026 Iulian Petcu. Toate drepturile rezervate. '
    'Cod proprietar: copierea, modificarea, decompilarea sau distribuirea fara acordul scris al '
    'autorului sunt interzise si se pedepsesc conform legii. Vezi LICENTA.md.')
_cp = CustomPropertyList()
_cp.append(StringProperty(name='Copyright', value='© 2026 Iulian Petcu. Toate drepturile rezervate.'))
_cp.append(StringProperty(name='Autor', value='Iulian Petcu'))
_cp.append(StringProperty(name='Licenta', value='Proprietar - utilizare doar cu acord scris. Vezi LICENTA.md.'))
wb.custom_doc_props = _cp

wb.active = 0
for s in wb.worksheets:
    s.sheet_view.tabSelected = s.title == 'Panou'
wb.save(OUT)

# ================================================================== forme (DrawingML) + vbaProject.bin
EMU_PT, EMU_PX = 12700, 9525

def col_px(w):
    return int(w * 7 + 5)

def geometrie(foaie):
    lat = LATIMI.get(foaie, {}); inal = INALTIMI.get(foaie, {})
    cw = lambda i: col_px(lat.get(i + 1, 8.43)) * EMU_PX      # 0-based
    rh = lambda i: int(inal.get(i + 1, 15) * EMU_PT)
    return cw, rh

def localizeaza(pos, marime):
    i = 0
    while pos >= marime(i):
        pos -= marime(i); i += 1
    return i, pos

def ancora(foaie, x, y, cx, cy):
    cw, rh = geometrie(foaie)
    c1, o1 = localizeaza(x, cw); r1, p1 = localizeaza(y, rh)
    c2, o2 = localizeaza(x + cx, cw); r2, p2 = localizeaza(y + cy, rh)
    return c1, o1, r1, p1, c2, o2, r2, p2

def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')

def forma(id_, foaie, nume, text, macro, x, y, cx, cy, bg, fg, sz, descr=''):
    c1, o1, r1, p1, c2, o2, r2, p2 = ancora(foaie, x, y, cx, cy)
    d = ' descr="%s"' % esc(descr) if descr else ''
    return f'''<xdr:twoCellAnchor editAs="absolute">
<xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{o1}</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>{p1}</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>{o2}</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>{p2}</xdr:rowOff></xdr:to>
<xdr:sp macro="[0]!{macro}" textlink="">
<xdr:nvSpPr><xdr:cNvPr id="{id_}" name="{nume}"{d}/><xdr:cNvSpPr/></xdr:nvSpPr>
<xdr:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 20000"/></a:avLst></a:prstGeom>
<a:solidFill><a:srgbClr val="{bg}"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>
<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" lIns="50800" tIns="25400" rIns="50800" bIns="25400" anchor="ctr"/><a:lstStyle/>
<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ro-RO" sz="{sz * 100}" b="1"><a:solidFill><a:srgbClr val="{fg}"/></a:solidFill><a:latin typeface="{FONT_UI}"/><a:cs typeface="{FONT_UI}"/></a:rPr><a:t>{esc(text)}</a:t></a:r></a:p>
</xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>'''

def desen(foaie):
    tip, lista_forme = FORME[foaie]
    cw, rh = geometrie(foaie)
    parti = []
    for i, b in enumerate(lista_forme, 2):
        if tip == 'bara':
            top_pt = sum(BANNER_H[r] for r in (1, 2, 3)) + (BANNER_H[4] - BARA_INALTIME) / 2
            x = int((BARA_STANGA + b['index'] * (b['lat'] + BARA_PAS)) * EMU_PT)
            y = int(top_pt * EMU_PT)
            parti.append(forma(i, foaie, b['nume'], b['text'], b['macro'], x, y, int(b['lat'] * EMU_PT),
                               int(BARA_INALTIME * EMU_PT), b['fill'], b['fg'], 9))
        else:
            z = b['zona'].split(':')
            a = coordinate_from_string(z[0]); e = coordinate_from_string(z[-1])
            ca, ra = column_index_from_string(a[0]) - 1, a[1] - 1
            ce, re_ = column_index_from_string(e[0]) - 1, e[1] - 1
            x0 = sum(cw(k) for k in range(ca)); y0 = sum(rh(k) for k in range(ra))
            x1 = sum(cw(k) for k in range(ce + 1)); y1 = sum(rh(k) for k in range(re_ + 1))
            pad = 3 * EMU_PT
            if 'jumatate' in b:          # jumatate de celula (stanga / dreapta)
                mij = (x0 + x1) // 2
                x0, x1 = (x0, mij + int(1.5 * EMU_PT)) if b['jumatate'] == 0 else (mij - int(1.5 * EMU_PT), x1)
            parti.append(forma(i, foaie, b['nume'], b['text'], b['macro'], x0 + pad, y0 + pad,
                               x1 - x0 - 2 * pad, y1 - y0 - 2 * pad, b['fill'], b['fg'], b['sz'], b.get('descr', '')))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + ''.join(parti) + '</xdr:wsDr>')

zin = zipfile.ZipFile(OUT)
wbxml = zin.read('xl/workbook.xml').decode()
rels = zin.read('xl/_rels/workbook.xml.rels').decode()
parte = {}
for nume in FORME:
    rid = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="(rId\d+)"' % re.escape(nume), wbxml).group(1)
    rel = [m for m in re.findall(r'<Relationship [^>]*/>', rels) if 'Id="%s"' % rid in m][0]
    parte[re.search(r'Target="([^"]+)"', rel).group(1).lstrip('/')] = nume
parte = {('xl/' + k if not k.startswith('xl/') else k): v for k, v in parte.items()}

tmp = OUT + '.tmp'
zout = zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED)
REL_DESEN = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing'
scrise_rels = set()
for n in zin.namelist():
    data = zin.read(n)
    if n == 'xl/vbaProject.bin':
        data = open(VBA_BIN, 'rb').read()
    elif n in parte:
        s = data.decode()
        if 'xmlns:r=' not in s.split('>', 2)[1]:
            s = s.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
        tag = '<drawing r:id="rIdDesen"/>'
        for ancora_xml in ('<legacyDrawing', '<tableParts', '<extLst', '</worksheet>'):
            if ancora_xml in s:
                s = s.replace(ancora_xml, tag + ancora_xml, 1)
                break
        data = s.encode()
    elif n.startswith('xl/worksheets/_rels/'):
        foaie_xml = 'xl/worksheets/' + n.split('/')[-1][:-5]
        if foaie_xml in parte:
            s = data.decode().replace('</Relationships>', '<Relationship Id="rIdDesen" Type="%s" Target="../drawings/desen_%s.xml"/></Relationships>'
                                      % (REL_DESEN, parte[foaie_xml]))
            data = s.encode(); scrise_rels.add(foaie_xml)
    elif n.startswith('xl/ctrlProps/') or n.startswith('xl/drawings/vmlDrawing'):
        continue                                  # butoanele gri vechi (v2), nereferite
    elif n == '[Content_Types].xml':
        s = data.decode()
        extra = ''.join('<Override PartName="/xl/drawings/desen_%s.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' % f
                        for f in FORME)
        data = s.replace('</Types>', extra + '</Types>').encode()
    zout.writestr(n, data)
for foaie_xml, nume in parte.items():
    zout.writestr('xl/drawings/desen_%s.xml' % nume, desen(nume).encode())
    if foaie_xml not in scrise_rels:
        zout.writestr('xl/worksheets/_rels/' + foaie_xml.split('/')[-1] + '.rels',
                      ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rIdDesen" Type="%s" Target="../drawings/desen_%s.xml"/></Relationships>' % (REL_DESEN, nume)).encode())
zout.close(); zin.close()
shutil.move(tmp, OUT)

print('scris', OUT, '| Config', ultim_cfg, 'randuri | sisteme', ', '.join(PROFILE), '| pasi', len(pasi),
      '| livrati', ', '.join('%s %d' % (k, len(v)) for k, v in PASI_LIVRATI.items()), '| sabloane %d randuri' % SABLOANE_RANDURI, '| log', ultim_log - RAND_CAP_LOG,
      '| rezultate', ultim_rez - RAND_CAP_REZ)
