"""Pasii livrati (pasi_livrate/*.tsv si pasi_S4.tsv) trec verificarea din editorul de pasi
(EditorPasi.ProblemePasi, ca butonul "Verifica pasii"): ferestre, actiuni, valori, timeout.
Blocul Tichet (pasi_livrate/TICHET.tsv) e comun: in registru sta in fata pasilor fiecarui sistem
(pasi_s4hana.cu_tichet). Fisierele sistemelor nu-l au; foile din registru il au o singura data.
Ruleaza EditorPasi.bas (generat din EditorPasi.tmpl) in LibreOffice Basic (VBASupport).
    python3 tools/test_pasi_livrati.py
"""
import os, sys, csv, glob, subprocess, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_pasi_')
OUT = SCR + '/out.txt'
import pasi_s4hana
fisiere = sorted(glob.glob(os.path.join(AICI, 'pasi_livrate', '*.tsv'))) + [os.path.join(AICI, 'pasi_S4.tsv')]
seturi = []
for f in fisiere:
    seturi.append((os.path.basename(f), [(r + [''] * 10)[:10] for r in csv.reader(open(f, encoding='utf-8'), delimiter='\t')][1:]))
# foile din registru: blocul Tichet + pasii sistemului, renumerotati
CHEI = ['nr', 'activ', 'bloc', 'fer', 'titlu', 'act', 'val', 'creeaza', 'timeout', 'obs']
for nume, rows in list(seturi):
    if nume == 'TICHET.tsv':
        continue
    pasi = [dict(zip(CHEI, r)) for r in rows]
    for p in pasi:
        p['nr'] = int(p['nr'])
    seturi.append(('registru:' + nume, [[str(p[k]) for k in CHEI] for p in pasi_s4hana.cu_tichet(pasi)]))
corp = []
for nume, rows in seturi:
    corp.append('    Erase V: ReDim V(1 To %d, 1 To 10)' % len(rows))
    for i, r in enumerate(rows, 1):
        r = (r + [''] * 10)[:10]
        for c in range(10):
            corp.append('    V(%d, %d) = %s' % (i, c + 1, vb(r[c])))
    corp.append('    Set g = New Collection')
    corp.append('    rez = EditorPasi.ProblemePasi(V, 13, g)')
    corp.append('    Print #fis, "F" & Chr(9) & %s & Chr(9) & %d & Chr(9) & Replace(Replace(rez, Chr(13), " "), Chr(10), " / ")' % (vb(nume), len(rows)))
    corp.append('    Print #fis, "T" & Chr(9) & %s & Chr(9) & EditorPasi.BlocuriTichet(V)' % vb(nume))
# un set gresit: trebuie sa iasa probleme (verificarea chiar verifica)
gresite = [['1', 'DA', 'X', 'XYZ', 'Titlu', 'TASTE', 'ENTER', '', '', ''],
           ['2', 'DA', 'X', 'SAP', 'Titlu', 'ASTEAPTA_FISIER', '', '', '', ''],
           ['3', 'DA', 'X', 'WEB', 'CSM/FSM', 'CITESTE', 'ALTCEVA', '', '', ''],
           # v3.10: DACA = conditie, cu Fereastra -, o valoare {F:...} si un Bloc
           ['4', 'DA', 'SCB', 'SAP', 'Item Data', 'DACA', '{F:LZB-Kennzeichen (1)}', '', '', ''],
           ['5', 'DA', '', '-', '', 'DACA', '{F:LZB-Kennzeichen (1)}', '', '', ''],
           ['6', 'DA', 'SCB', '-', '', 'DACA', '555', '', '', ''],
           # v3.10: ASTEAPTA_LISTA = cu Fereastra - si milisecunde (sau gol)
           ['7', 'DA', 'X', 'SAP', 'Header Data', 'ASTEAPTA_LISTA', '1500', '', '', ''],
           ['8', 'DA', 'X', '-', '', 'ASTEAPTA_LISTA', 'mult', '', '', ''],
           # v3.98: VERIFICA = Fereastra SAP / POPUP, textul asteptat, iar blocul de dupa RELUARE: exista si se poate relua
           ['9', 'DA', 'X', '-', '', 'VERIFICA', '{F:Customer Number}', '', '', ''],
           ['10', 'DA', 'X', 'SAP', 'Header Data', 'VERIFICA', '|RELUARE:X', '', '', ''],
           ['11', 'DA', 'X', 'SAP', 'Header Data', 'VERIFICA', '{F:A}|RELUARE:Nimic', '', '', ''],
           ['12', 'DA', 'Z', 'SAP', 'Change', 'CITESTE', 'FACTURA', '', '', ''],
           ['13', 'DA', 'Z', 'SAP', 'Change', 'VERIFICA', '{F:A}|RELUARE:Z', '', '', '']]
corp.append('    Erase V: ReDim V(1 To %d, 1 To 10)' % len(gresite))
for i, r in enumerate(gresite, 1):
    for c in range(10):
        corp.append('    V(%d, %d) = %s' % (i, c + 1, vb(r[c])))
corp.append('    Set g = New Collection')
corp.append('    rez = EditorPasi.ProblemePasi(V, 13, g)')
corp.append('    Print #fis, "G" & Chr(9) & g.Count & Chr(9) & Replace(Replace(rez, Chr(13), " "), Chr(10), " / ")')
test = r'''Option VBASupport 1
Option Explicit
Private V() As Variant
Sub Main()
    Dim fis As Integer, rez As String
    Dim g As Collection
    fis = FreeFile
    Open "%(out)s" For Output As #fis
    On Error GoTo Eroare
%(corp)s
    Print #fis, "SFARSIT"
    Close #fis
    Exit Sub
Eroare:
    Print #fis, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #fis
End Sub
''' % dict(out=OUT, corp='\n'.join(corp))
module = ['RitmLogica', 'EditorPasi', 'TestPasiLivrati']
instaleaza({'RitmLogica': os.path.join(AICI, '..', 'vba', 'RitmLogica.bas'),
            'EditorPasi': os.path.join(AICI, '..', 'vba', 'EditorPasi.bas')}, {'TestPasiLivrati': test})
r = ruleaza('Standard.TestPasiLivrati.Main', 150)
curata(module)
if not os.path.exists(OUT):
    print('NU A RULAT', r.stdout[-1500:], r.stderr[-1500:])
    sys.exit(1)
txt = open(OUT, 'rb').read().decode('utf-8', 'replace')
rau = []
for l in txt.splitlines():
    p = l.split('\t')
    if p[0] == 'F':
        ok = (p[3].strip() == '')
        print(('OK    ' if ok else 'ESUAT ') + '%s: %s pasi%s' % (p[1], p[2], '' if ok else ' -> ' + p[3]))
        if not ok: rau.append(p[1])
    elif p[0] == 'T':
        # fiecare foaie din registru are blocul Tichet o singura data, la inceput; PT are la sfarsit si
        # blocul Tichet inchidere (v3.22: TICHET_INCHIDE)
        asteptat = {'TICHET.tsv': 'Tichet', 'PT.tsv': 'Tichet inchidere', 'registru:PT.tsv': 'Tichet;Tichet inchidere',
                    'POE.tsv': 'Tichet inchidere', 'registru:POE.tsv': 'Tichet;Tichet inchidere',
                    'pasi_S4.tsv': 'Tichet inchidere', 'registru:pasi_S4.tsv': 'Tichet;Tichet inchidere',
                    # v3.48: EP1 - PDF-ul facturii si binder-ul final au nevoie de dosarul tichetului
                    'EP1.tsv': 'Factura PDF;Tichet inchidere', 'registru:EP1.tsv': 'Tichet;Factura PDF;Tichet inchidere'}.get(p[1], '')
        tichet = p[2] if len(p) > 2 else ''
        ok = asteptat is None or tichet == asteptat
        print(('OK    ' if ok else 'ESUAT ') + '%s: blocuri de tichete = %r' % (p[1], tichet))
        if not ok: rau.append('tichet ' + p[1])
    elif p[0] == 'G':
        ok = (p[1] == '12')
        print(('OK    ' if ok else 'ESUAT ') + 'pasi gresiti prinsi: %s din 12%s' % (p[1], '' if ok else ' -> ' + p[2]))
        if not ok: rau.append('gresite')
    elif l.startswith('EROARE'):
        print(l); rau.append('eroare')
if 'SFARSIT' not in txt: rau.append('incomplet')
# v3.10: fiecare {F:camp} din pasii PT exista in formularul livrat (sabloane_livrate/PPT.tsv) sau e o adresa
import re
campuri_ppt = {l.split('\t')[4] for l in open(os.path.join(AICI, 'sabloane_livrate', 'PPT.tsv'), encoding='utf-8')
               if l.split('\t')[1:2] == ['CAMP']}
lipsa = []
for r in csv.reader(open(os.path.join(AICI, 'pasi_livrate', 'PT.tsv'), encoding='utf-8'), delimiter='\t'):
    for m in re.finditer(r'\{F:([^}]*)\}', r[6] if len(r) > 6 else ''):
        camp = m.group(1).rsplit('|', 1)[0] if '|' in m.group(1) else m.group(1)
        for parte in camp.split('+'):
            parte = parte.strip()
            if parte not in campuri_ppt and not re.fullmatch(r'[A-Z]{1,3}[0-9]{1,7}', parte):
                lipsa.append('pasul %s: %s' % (r[0], parte))
ok = not lipsa
print(('OK    ' if ok else 'ESUAT ') + 'pasii PT folosesc doar campuri din formularul livrat PPT (%d campuri)%s' %
      (len(campuri_ppt), '' if ok else ' -> lipsesc: ' + ', '.join(lipsa)))
if not ok: rau.append('campuri PPT')
# v3.12: dupa ENTER-ul de dupa descrierea pozitiei SAP poate deschide popup-ul "Information"
# ("Taxes have been re-determined"): un pas optional il inchide inainte de UP F2 (Item Data)
pt = [r for r in csv.reader(open(os.path.join(AICI, 'pasi_livrate', 'PT.tsv'), encoding='utf-8'), delimiter='\t')][1:]
i_f2 = next((i for i, r in enumerate(pt) if r[5] == 'TASTE' and r[6] == 'UP F2'), None)
ant = pt[i_f2 - 1] if i_f2 else None
ok = ant is not None and ant[3] == 'POPUP' and ant[4] == 'Information' and ant[5] == 'TASTE_DACA_APARE' and ant[6] == 'ENTER'
print(('OK    ' if ok else 'ESUAT ') + 'PT: popup-ul Information (taxe) se inchide inainte de UP F2%s' %
      ('' if ok else ' -> pasul dinainte: %r' % (ant[:7] if ant else None)))
if not ok: rau.append('popup taxe')
# v3.14: dupa SCB Ind. (3 cifre = camp plin) SAP sare singur in campul urmator, doar daca lista de istoric
# nu l-a oprit. Intoarcerea la taburi porneste mereu din SCB Ind.: URMATORUL (ajunge sigur in campul
# urmator) + SHIFT+TAB (inapoi in SCB Ind.), apoi tastele numarate din SCB Ind.
i_scb = next((i for i, r in enumerate(pt) if r[2] == 'SCB' and r[5] == 'TEXT'), None)
dupa = pt[i_scb + 1] if i_scb is not None else None
ok = dupa is not None and dupa[5] == 'TASTE' and dupa[6].upper().startswith('URMATORUL SHIFT+TAB ')
print(('OK    ' if ok else 'ESUAT ') + 'PT: dupa SCB Ind. intoarcerea porneste din SCB Ind. (URMATORUL SHIFT+TAB)%s' %
      ('' if ok else ' -> %r' % (dupa[6] if dupa else None)))
if not ok: rau.append('scb')
# v3.16: blocul SCB deschide singur Conditions (ENTER la sfarsit); fara SCB, blocul "Fara SCB" (DACA cu
# FARA_SCB_PT pe acelasi camp, din v4.06; FARA_COD:3 in v3.20-v4.05; LIPSA in v3.16-v3.19) face Shipping > Conditions cu RIGHT*2 ENTER
dupa = pt[i_scb + 1] if i_scb is not None else None
i_fara = next((i for i, r in enumerate(pt) if r[5] == 'DACA' and r[6].endswith('|FARA_SCB_PT}')), None)
# v4.12: intre ele, ASTEAPTA_SCHIMBARE cu MIN / FARA_SCB (Conditions deschis? altfel SCB Ind. gri)
ok = (dupa is not None and dupa[6].upper().endswith(' ENTER') and i_fara == i_scb + 3
      and pt[i_scb + 2][5] == 'ASTEAPTA_SCHIMBARE' and 'FARA_SCB:' in pt[i_scb + 2][6]
      and pt[i_fara][6] == '{F:LZB-Kennzeichen (1)|FARA_SCB_PT}' and pt[i_fara + 1][2] == pt[i_fara][2]
      and pt[i_fara + 1][5] == 'TASTE' and pt[i_fara + 1][6] == 'RIGHT*2 ENTER')
print(('OK    ' if ok else 'ESUAT ') + 'PT: cu SCB Conditions se deschide din blocul SCB; fara SCB din blocul "Fara SCB"%s' %
      ('' if ok else ' -> %r / %r' % (dupa[6] if dupa else None, pt[i_scb + 2][:7] if i_scb is not None else None)))
if not ok: rau.append('fara scb')
# J35 se foloseste in Account assignment pentru celelalte fluxuri PT, iar la ZLA8 / SAN apare in text.
J35 = '{F:Sender-CO-Objekt in der GmbH (3) [1] J35}'
cu_j35 = [i for i, r in enumerate(pt) if J35 in r[6] and r[5] != 'DACA']
bloc_cc = {pt[i][2] for i in cu_j35}
i_dacc = next((i for i, r in enumerate(pt) if r[5] == 'DACA' and r[6] == J35[:-1] + '|CENTRU_ANTET_PT}'), None)
text_cc = [r for r in pt if J35[:-1] + '|RAND_NOU_CENTRU_PT}' in r[6]]
ok = (i_dacc is not None and len(bloc_cc) == 1 and pt[i_dacc][2] in bloc_cc and pt[i_dacc][2] != 'VA01'
      and all(pt[k][2] == pt[i_dacc][2] for k in range(i_dacc, max(cu_j35) + 1))
      and len(text_cc) == 1 and text_cc[0][5] == 'TEXT' and text_cc[0][6].startswith('{F:Detaillierte'))
print(('OK    ' if ok else 'ESUAT ') + 'PT: centrul de cost (J35) este conditionat in antet si in textul facturii%s' %
      ('' if ok else ' -> blocuri %r, DACA la %r' % (bloc_cc, i_dacc)))
if not ok: rau.append('centru cost')
# v3.74: la ZLA8 / SAN tot Vertragsnummer (H75) intra in textul facturii, la sfarsit (RAND_NOU_PO_PT, nu RAND_NOU_PO)
ok = (len(text_cc) == 1 and text_cc[0][6].endswith('{F:Vertragsnummer|RAND_NOU_PO_PT}')
      and not any('|RAND_NOU_PO}' in r[6] for r in pt))
print(('OK    ' if ok else 'ESUAT ') + 'PT: textul facturii se termina cu Vertragsnummer (RAND_NOU_PO_PT)%s' %
      ('' if ok else ' -> %r' % (text_cc[0][6] if text_cc else None)))
if not ok: rau.append('vertragsnummer text')
# v3.74: Purch. Order No. la ZLA8 / SAN si din "PurchaseOrderNr.'..." (dupa DOAR_PO, inainte de K35)
PO_PT = '{F:Vertragsnummer|DOAR_PO}||{F:Vertragsnummer|PO_VANZARE_PT}||{F:Vertragsnummer|REFERINTA_PT}||{F:Empfänger CO-Objekt (beim Kunden) [1]|FARA_PO}||{F:Auftragsart+Auftragsgrund|PO_OPTIONAL_PT}'
ok = any(r[5] == 'TEXT' and r[6] == PO_PT for r in pt)
print(('OK    ' if ok else 'ESUAT ') + 'PT: Purch. Order No. ia PO-ul si din PurchaseOrderNr. la ZLA8 / SAN (PO_VANZARE_PT)')
if not ok: rau.append('po vanzare')
# v4.12: dupa intoarcerea din SCB (Conditions), ecranul trebuie sa se schimbe mult; altfel SCB Ind. e gri -> comanda fara SCB
_iscb = next((i for i, r in enumerate(pt) if r[2] == 'SCB' and r[6] == 'URMATORUL SHIFT+TAB CTRL+TAB*7 LEFT*8 ENTER'), -1)
_itxt = next((i for i, r in enumerate(pt) if r[5] == 'TASTE' and r[6] == 'CTRL+TAB*5 RIGHT*3 ENTER'), -1)
ok = (_iscb >= 0 and pt[_iscb + 1][2:7] == ['SCB', 'SAP', 'Item Data', 'ASTEAPTA_SCHIMBARE', '500|2000|MIN:10000|FARA_SCB:VA01']
      and pt[_iscb + 2][2] == 'Fara SCB' and pt[0][2] == 'VA01'
      and _itxt >= 0 and pt[_itxt + 1][5:7] == ['ASTEAPTA_SCHIMBARE', '500|2000|MIN:10000'])
print(('OK    ' if ok else 'ESUAT ') + 'PT: dupa SCB verifica deschiderea Conditions (MIN, FARA_SCB:VA01) si la Texts (MIN)')
if not ok: rau.append('scb gri')
# v3.19: materialul poate avea un cod in paranteza ("F01S7700A3 (MAE)"): se scrie doar numarul
MAT = '{F:SNR-Nr. [1]|FARA_PARANTEZE}||{F:SNR-Nr. [1]}'
ok = any(r[5] == 'TEXT' and r[6] == MAT for r in pt) and not any(r[6] == '{F:SNR-Nr. [1]}' for r in pt)
print(('OK    ' if ok else 'ESUAT ') + 'PT: materialul se scrie fara textul din paranteza (%s)' % MAT)
if not ok: rau.append('material')
# v3.20: SCB Ind. e valid doar ca un cod de 3 cifre ("Empty" in formular nu e SCB). v4.06: SCB_PT / FARA_SCB_PT
# (ca COD:3 / FARA_COD:3, dar la ZLA3 / SRD SAP pune singur SCB Ind.: blocul SCB se sare, Fara SCB ruleaza)
scb = [r[6] for r in pt if 'LZB-Kennzeichen' in r[6]]
ok = scb == ['{F:LZB-Kennzeichen (1)|SCB_PT}', '{F:LZB-Kennzeichen (1)|SCB_PT}', '{F:LZB-Kennzeichen (1)|FARA_SCB_PT}']
print(('OK    ' if ok else 'ESUAT ') + 'PT: SCB doar cu un cod de 3 cifre si nu la ZLA3 / SRD (SCB_PT / FARA_SCB_PT)%s' % ('' if ok else ' -> %r' % scb))
if not ok: rau.append('scb cod')
# v3.21: conditia de pret: ZR02 la ZLA8 cu SAN (Auftragsart + Auftragsgrund), altfel ZR03
CND = '{F:Auftragsart+Auftragsgrund|INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03}'
ok = sum(1 for r in pt if r[5] == 'TEXT' and r[6] == CND) == 1 and not any(r[6] == 'ZR03' for r in pt)
print(('OK    ' if ok else 'ESUAT ') + 'PT: conditia de pret ZR02 la ZLA8 + SAN, altfel ZR03')
if not ok: rau.append('ZR02')
# v3.22: blocul Tichet = TICHET_DESCHIDE (API ServiceNow prin EdgeDriver) + ASTEAPTA_FISIER; PT inchide tichetul
# cu facturile citite (TICHET_INCHIDE {FACTURI}), dupa CITESTE FACTURA
tic = [r for r in csv.reader(open(os.path.join(AICI, 'pasi_livrate', 'TICHET.tsv'), encoding='utf-8'), delimiter='\t')][1:]
ok = [(r[3], r[5]) for r in tic] == [('-', 'TICHET_DESCHIDE'), ('-', 'ASTEAPTA_FISIER')]
print(('OK    ' if ok else 'ESUAT ') + 'TICHET.tsv: TICHET_DESCHIDE + ASTEAPTA_FISIER%s' % ('' if ok else ' -> %r' % [(r[3], r[5]) for r in tic]))
if not ok: rau.append('tichet deschide')
inch = [i for i, r in enumerate(pt) if r[5] == 'TICHET_INCHIDE']
cit = [i for i, r in enumerate(pt) if r[5] == 'CITESTE' and r[6] == 'FACTURA']
ok = (len(inch) == 1 and pt[inch[0]][6] == '{FACTURI}' and pt[inch[0]][3] == '-' and pt[inch[0]][2] == 'Tichet inchidere'
      and cit and inch[0] > cit[-1])
print(('OK    ' if ok else 'ESUAT ') + 'PT: TICHET_INCHIDE {FACTURI} in blocul Tichet inchidere, dupa CITESTE FACTURA')
if not ok: rau.append('tichet inchide')
# v3.28: sistemul POE (SAP POE; pasii optimizati de tine in v3.29, preluati exact): ca S4, cu tranzactia de upload /RB04/YP3_CMR_DMR_N, varianta VF04 IULIAN_947W,
# exporturile citite dupa coloana "SD Document" si tichetul inchis la sfarsit
_poe_cale = os.path.join(AICI, 'pasi_livrate', 'POE.tsv')
poe = [r for r in csv.reader(open(_poe_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_poe_cale) else []
_v = [r[6] for r in poe]
_cr = [r[7] for r in poe if r[7]]
ok = (bool(poe) and '/n/RB04/YP3_CMR_DMR_N' in _v and '{CALE_FISIER}' in _v and 'IULIAN_947W' in _v
      and '/nVF04' in _v and '/nV.21' in _v and _cr == ['COMANDA', 'FACTURA']
      and any(r[5] == 'EXPORT' and ';SD Document;COMENZI;' in r[6] and 'Sold-To' in r[6] for r in poe)
      and any(r[5] == 'EXPORT' and r[6].endswith(';SD Document;FACTURI') for r in poe)
      and [r[5] for r in poe][-2:] == ['TICHET_INCHIDE', 'TASTE_PANA_LA'])
print(('OK    ' if ok else 'ESUAT ') + 'POE: upload, varianta VF04, V.21, exporturi dupa SD Doc., tichet inchis')
if not ok: rau.append('POE')
# v3.31: template-ul S4 mass upload e recunoscut (foaia Upload_file) -> sistemul S4, ca POE -> POE
def _sab(nume):
    c = os.path.join(AICI, 'sabloane_livrate', nume)
    return [r for r in csv.reader(open(c, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(c) else []
_s4 = _sab('S4.tsv')
_hdr = [r for r in _s4 if r[1] == 'SABLON']
ok = (len(_hdr) == 1 and _hdr[0][2] == 'Upload_file' and _hdr[0][6] == 'S4'
      and sum(1 for r in _s4 if r[1] == 'ETICHETA' and r[2] == 'Upload_file') >= 50
      and [r[6] for r in _sab('POE.tsv') if r[1] == 'SABLON'] == ['POE'])
print(('OK    ' if ok else 'ESUAT ') + 'sabloane livrate: S4 (Upload_file) -> S4, POE (Request) -> POE')
if not ok: rau.append('sablon S4')
# v3.45: S4 face output VF31 la final, cu facturile fisierului, dupa inchiderea tichetului
s4 = [r for r in csv.reader(open(os.path.join(AICI, 'pasi_S4.tsv'), encoding='utf-8'), delimiter='\t')][1:]
vf = [r for r in s4 if r[2] == 'Output VF31']
i_inch = next((i for i, r in enumerate(s4) if r[5] == 'TICHET_INCHIDE'), -1)
ok = (len(vf) == 15 and s4[-15:] == vf and 0 <= i_inch < len(s4) - 15
      and ('TEXT', 'VF31') in [(r[5], r[6]) for r in vf]
      and ('-', 'CLIPBOARD', '{FACTURI}') in [(r[3], r[5], r[6]) for r in vf]
      and any(r[3] == 'POPUP' and r[4] == 'Multiple Selection for Billing Document' and r[6] == 'CTRL+TAB TAB*8 ENTER' for r in vf)
      and any(r[3] == 'POPUP' and r[6] == 'F8' for r in vf)
      and [r[6] for r in vf if r[5] == 'TASTE' and r[4] == 'Output from Billing'] ==
          ['CTRL+TAB TAB*2 ENTER', 'F8', 'CTRL+TAB*4 TAB*2 ENTER', 'CTRL+TAB ENTER']  # v3.69: F8 afiseaza lista
      and all('DE CONFIRMAT' in r[9] for r in vf[8:14])  # pasii 64-69: titlul listei de dupa execute
      and [(r[3], r[5], r[6]) for r in vf[6:11]] ==  # v3.69: asteptari dupa SAP in jurul fiecarui F8 din VF31
          [('POPUP', 'ASTEAPTA_SCHIMBARE', '500|800'), ('POPUP', 'TASTE', 'F8'),
           ('SAP', 'ASTEAPTA_SCHIMBARE', '300|3000'), ('SAP', 'TASTE', 'F8'), ('SAP', 'ASTEAPTA_SCHIMBARE', '300|3000')]
      and (vf[-1][4], vf[-1][5], vf[-1][6]) == ('SAP Easy Access', 'TASTE_PANA_LA', 'F3|5')
      and [int(r[0]) for r in s4] == list(range(1, len(s4) + 1)))
print(('OK    ' if ok else 'ESUAT ') + 'S4: blocul Output VF31 la final (facturile in selectia multipla, F8, procesare, F3)')
if not ok: rau.append('S4 VF31')
# v3.69: VF04 calibrat de utilizator: F8 in selectia multipla, pauza, F8 (Display Billing List), F9 (Collective Billing = FACTURA)
vf04 = [r for r in s4 if r[2] == 'Facturare VF04']
_i = next((i for i, r in enumerate(vf04) if r[5] == 'TASTE' and r[6] == 'CTRL+TAB TAB*7 ENTER'), -1)
_t = [(r[3], r[4], r[5], r[6], r[7]) for r in vf04[_i + 1:_i + 7]] if _i >= 0 else []
ok = (_t == [('POPUP', 'Multiple Selection for SD Document', 'ASTEAPTA_SCHIMBARE', '400|800', ''),
             ('POPUP', 'Multiple Selection for SD Document', 'TASTE', 'F8', ''),
             ('POPUP', 'Multiple Selection for SD Document', 'ASTEAPTA_SCHIMBARE', '200|800', ''),
             ('POPUP', 'Multiple Selection for SD Document', 'TASTE', 'F8', ''),
             ('SAP', 'Maintain Billing Due List', 'ASTEAPTA_SCHIMBARE', '800|5000', ''),
             ('SAP', 'Maintain Billing Due List', 'TASTE', 'F9', 'FACTURA')]
      and [r[7] for r in s4].count('FACTURA') == 1)
print(('OK    ' if ok else 'ESUAT ') + 'S4: VF04 cu F8, pauza, F8 (Display Billing List), F9 = FACTURA (v3.69)')
if not ok: rau.append('S4 VF04')
# v3.45: ghidul numeste pasii VF31 cu numerele din foaia Pasi_S4 (blocul Tichet in fata), nu din pasi_S4.tsv
_reg = pasi_s4hana.cu_tichet([dict(zip(CHEI, r), nr=int(r[0])) for r in s4])
_vf = [p['nr'] for p in _reg if p['bloc'] == 'Output VF31']
_lista = next((p['nr'] for p in _reg if p['bloc'] == 'Output VF31' and p['act'] == 'ASTEAPTA_SCHIMBARE' and p['titlu'] == 'Output from Billing'), 0)
_conf = [p['nr'] for p in _reg if p['bloc'] == 'Output VF31' and 'DE CONFIRMAT' in p['obs']]
_ghid = open(os.path.join(AICI, '..', 'livrabile', 'GHID.md'), encoding='utf-8').read()
_ghid = _ghid[_ghid.find('## S4: output VF31'):][:6000]  # doar sectiunea VF31 (PT are alt "pasul 61")
_cer = ['pașii %d–%d din `Pasi_S4`' % (_vf[0], _vf[-1]), 'la pasul %d' % _lista, 'pașii %d–%d au „DE CONFIRMAT”' % (_conf[0], _conf[-1])] if _vf and _conf else ['?']
_lipsa = [c for c in _cer if c not in _ghid]
ok = not _lipsa and 'pașii 53–65' not in _ghid and 'pasul 61' not in _ghid
print(('OK    ' if ok else 'ESUAT ') + 'GHID: pasii VF31 cu numerele din foaia Pasi_S4 (%s)%s' % (', '.join(_cer), '' if ok else ' -> lipsesc: %r' % _lipsa))
if not ok: rau.append('GHID numere VF31')
nr = [int(r[0]) for r in pt]
ok = nr == list(range(1, len(pt) + 1))
print(('OK    ' if ok else 'ESUAT ') + 'PT.tsv: pasii numerotati 1..%d fara goluri' % len(pt))
if not ok: rau.append('numerotare PT')
# v3.46: formularul Commercial Spares livrat curatat, MOBIL (randuri mutate), fara sistem si fara valori exemplu
_sp_cale = os.path.join(AICI, 'sabloane_livrate', 'SPARES.tsv')
sp = [r for r in csv.reader(open(_sp_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_sp_cale) else []
_sab = [r for r in sp if r[1] == 'SABLON']
_et = {(r[3], r[4]) for r in sp if r[1] == 'ETICHETA'}
_cp = {r[4]: r[3] for r in sp if r[1] == 'CAMP'}
ok = (len(_sab) == 1 and _sab[0][0] == 'Spares' and _sab[0][2] == 'Data' and _sab[0][3] == 'MOBIL' and _sab[0][6] == 'EP1'
      and len(_et) == 19 and ('B192', 'Purchase Order Number') in _et and ('G183', 'Grand Total') in _et
      and not any(t.startswith(('Seal', 'Quote', 'Formula', 'Commercial Spares')) or t in ('TRY', 'Freight', 'Packing')
                  for _, t in _et)
      and _cp.get('Purchase Order Number') == 'C192' and _cp.get('Freight') == 'H181' and _cp.get('Currency') == 'E185'
      and _cp.get('Description [1]') == 'B23' and _cp.get('Totals [10]') == 'H32'
      and all(r[5] == '' for r in sp) and all(r[0] == 'Spares' for r in sp))
print(('OK    ' if ok else 'ESUAT ') + 'Spares: 19 etichete fixe, MOBIL, sistemul EP1 (v3.48), campurile antet / tabel [1]-[10] / subsol, fara valori exemplu')
if not ok: rau.append('spares')
# v3.61: formularul PPT in engleza (Individual charging, PTDE_PPT) -> PT, aceleasi campuri ca PPT.tsv, fara valori exemplu;
# nici PPT.tsv, nici PPT_EN.tsv nu cer denumirea veche de departament GS/OBC din B1/C85.
_pe_cale = os.path.join(AICI, 'sabloane_livrate', 'PPT_EN.tsv')
pe = [r for r in csv.reader(open(_pe_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_pe_cale) else []
_pe_sab = [r for r in pe if r[1] == 'SABLON']
_pe_et = {(r[3], r[4]) for r in pe if r[1] == 'ETICHETA'}
_pe_cp = {r[4]: r[3] for r in pe if r[1] == 'CAMP'}
_pp_et = {(r[3], r[4]) for r in csv.reader(open(os.path.join(AICI, 'sabloane_livrate', 'PPT.tsv'), encoding='utf-8'), delimiter='\t') if r[1:2] == ['ETICHETA']}
_pp_cp = {r[4]: r[3] for r in csv.reader(open(os.path.join(AICI, 'sabloane_livrate', 'PPT.tsv'), encoding='utf-8'), delimiter='\t') if r[1:2] == ['CAMP']}
ok = (len(_pe_sab) == 1 and _pe_sab[0][0] == 'PPT_EN' and _pe_sab[0][6] == 'PT'
      and _pe_cp == _pp_cp and len(_pe_et) >= 30
      and ('G15', 'PTDE_PPT') in _pe_et and ('C8', 'Document Type (invoice/credit note)') in _pe_et
      and ('G27', 'Order Type:') in _pe_et and ('C58', 'SP-No:') in _pe_et
      and not any(c in ('B1', 'C85') for c, _ in _pe_et)
      and not any(c in ('B1', 'C85') for c, _ in _pp_et)
      and all(r[5] == '' for r in pe) and all(r[0] == 'PPT_EN' for r in pe))
print(('OK    ' if ok else 'ESUAT ') + 'PPT_EN (v3.61): formularul PPT engleza -> PT (%d etichete, campuri identice cu PPT, fara B1/C85 GS/OBC)' % len(_pe_et))
if not ok: rau.append('ppt_en')
# v3.72: formularul PPT vechi (Einzelbeauftragung, G15 = PTDE) -> PT, aceleasi campuri ca PPT.tsv, fara B1/C85/C39 si fara valori exemplu
_pd_cale = os.path.join(AICI, 'sabloane_livrate', 'PPT_PTDE.tsv')
pd = [r for r in csv.reader(open(_pd_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_pd_cale) else []
_pd_sab = [r for r in pd if r[1] == 'SABLON']
_pd_et = {(r[3], r[4]) for r in pd if r[1] == 'ETICHETA'}
_pd_cp = {r[4]: r[3] for r in pd if r[1] == 'CAMP'}
ok = (len(_pd_sab) == 1 and _pd_sab[0][0] == 'PPT_PTDE' and _pd_sab[0][6] == 'PT'
      and _pd_cp == _pp_cp and len(_pd_et) >= 50
      and ('G15', 'PTDE') in _pd_et and ('J46', 'Verkaufsorganisation:') in _pd_et
      and not any(c in ('B1', 'C39', 'C85') for c, _ in _pd_et)
      and all(r[5] == '' for r in pd) and all(r[0] == 'PPT_PTDE' for r in pd))
print(('OK    ' if ok else 'ESUAT ') + 'PPT_PTDE (v3.72): formularul PPT vechi (PTDE) -> PT (%d etichete, campuri identice cu PPT, fara B1/C39/C85)' % len(_pd_et))
if not ok: rau.append('ppt_ptde')
# v3.57: formularul Chargeable livrat curatat, MOBIL (randuri mutate), legat de EP1, fara valori exemplu
_ch_cale = os.path.join(AICI, 'sabloane_livrate', 'CHARGEABLE.tsv')
ch = [r for r in csv.reader(open(_ch_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_ch_cale) else []
_ch_sab = [r for r in ch if r[1] == 'SABLON']
_ch_et = {(r[3], r[4]) for r in ch if r[1] == 'ETICHETA'}
_ch_cp = {r[4]: r[3] for r in ch if r[1] == 'CAMP'}
ok = (len(_ch_sab) == 1 and _ch_sab[0][0] == 'Chargeable' and _ch_sab[0][2] == 'Sheet1'
      and _ch_sab[0][3] == 'MOBIL' and _ch_sab[0][6] == 'EP1'
      and len(_ch_et) == 16 and ('D9', 'Invoice Request Form') in _ch_et and ('A48', 'SAP Text:') in _ch_et
      and _ch_cp.get('Invoice Number') == 'F6' and _ch_cp.get('Customer Number') == 'E12'
      and _ch_cp.get('Currency') == 'E29' and _ch_cp.get('Net') == 'E30' and _ch_cp.get('VAT') == 'E31'
      and _ch_cp.get('Gross') == 'E32' and _ch_cp.get('Text Description') == 'E35'
      and _ch_cp.get('Purchase Order Number') == 'E35' and _ch_cp.get('SAP Text') == 'E48'
      and _ch_cp.get('SAP Code') == 'F48'
      and all(r[5] == '' for r in ch) and all(r[0] == 'Chargeable' for r in ch))
print(('OK    ' if ok else 'ESUAT ') + 'Chargeable (v3.57): 16 etichete fixe, MOBIL, sistemul EP1, campurile F6 / E12 / E29-E32 / E35 / E48-F48, fara valori exemplu')
if not ok: rau.append('chargeable')
# v3.73: formularul JackR_EP1 (VO Invoice Request Form) livrat curatat, strict (fara MOBIL), legat de EP1, fara valori exemplu
_jr_cale = os.path.join(AICI, 'sabloane_livrate', 'JACKR_EP1.tsv')
jr = [r for r in csv.reader(open(_jr_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_jr_cale) else []
_jr_sab = [r for r in jr if r[1] == 'SABLON']
_jr_et = {(r[3], r[4]) for r in jr if r[1] == 'ETICHETA'}
_jr_cp = {r[4]: r[3] for r in jr if r[1] == 'CAMP'}
ok = (len(_jr_sab) == 1 and _jr_sab[0][0] == 'JackR_EP1' and _jr_sab[0][2] == 'Invoice'
      and _jr_sab[0][3] == '' and _jr_sab[0][6] == 'EP1'
      and ('B3', 'Invoice Number (finance only)') in _jr_et and ('B5', 'Invoice Request Form') in _jr_et
      and ('B19', 'Contact Name/Reference No') in _jr_et and not any(t.lower().startswith('credit') for _, t in _jr_et)
      and _jr_cp.get('Invoice Number') == 'C3' and _jr_cp.get('Customer Number') == 'C8'
      and _jr_cp.get('Contact Name at Company') == 'C19' and _jr_cp.get('Purchase Order Number') == 'C19'
      and _jr_cp.get('General Ledger Code') == 'C20' and _jr_cp.get('Currency') == 'C24'
      and _jr_cp.get('Net') == 'C25' and _jr_cp.get('VAT') == 'C26' and _jr_cp.get('Gross') == 'C27'
      and [_jr_cp.get('Text Description [%d]' % j) for j in range(1, 7)] == ['C%d' % r for r in range(30, 36)]
      and all(r[5] == '' for r in jr) and all(r[0] == 'JackR_EP1' for r in jr))
print(('OK    ' if ok else 'ESUAT ') + 'JackR_EP1 (v3.73): %d etichete in B, foaia Invoice, sistemul EP1, campurile C3 / C8 / C19-C27 / C30-C35, fara valori exemplu' % len(_jr_et))
if not ok: rau.append('jackr_ep1')
# v3.48: EP1 Spares - F-22, credit limit, text de corespondenta, ZINV, Simulate, Save, FB03, F.61, PDF, binder, tichet
_e_cale = os.path.join(AICI, 'pasi_livrate', 'EP1.tsv')
ep = [r for r in csv.reader(open(_e_cale, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(_e_cale) else []
def _i(cond):
    return next((i for i, r in enumerate(ep) if cond(r)), -1)
i_tx = _i(lambda r: r[5] == 'TEXT' and r[6] == '/nF-22')
i_e1 = _i(lambda r: r[4] == 'Add Customer Item' and r[5] == 'TASTE' and r[6] == 'ENTER')
i_cl = _i(lambda r: r[5] == 'CREDIT_LIMIT')
i_sv = _i(lambda r: r[7] == 'FACTURA')
i_ci = _i(lambda r: r[5] == 'CITESTE' and r[6] == 'FACTURA')
i_61 = _i(lambda r: r[5] == 'TEXT' and r[6] == '{FACTURA}' and r[4] == 'Trigger for Correspondence')
i_fm = _i(lambda r: r[5] == 'FACTURA_MAIL')
i_bf = _i(lambda r: r[5] == 'BINDER_FINAL')
i_cb = _i(lambda r: r[5] == 'CLIPBOARD' and r[6] == '{TEXT_SPARES}')
_v = [r[6] for r in ep]
_cer = {'{AZI}', '5570', '{LUNA}', '{F:Currency}', '{F:Customer Number}', '{F:Gross|0.00}', '{F:VAT|0.00}',
        '{F:Purchase Order Number|TEXT_PO_EP1}', '50', '{F:General Ledger Code}', '{F:Net|0.00}', '{COD_TVA}', 'ZINV',
        '/nFB03', '/nF.61', 'OMS_PDF-2-MAIL', 'SHIFT+F9'}
ok = (bool(ep) and [int(r[0]) for r in ep] == list(range(1, len(ep) + 1)) and i_tx == 1 and ep[0][6] == 'CTRL+/'
      and 0 <= i_e1 and i_cl == i_e1 + 1 and ep[i_cl][3] == '-' and ep[i_cl][6] == 'Add Customer Item'
      and sum(1 for r in ep if r[7]) == 1 and ep[i_sv][4] == 'Display Overview' and ep[i_sv][6] == 'CTRL+S'
      and 0 <= i_cb and ep[i_cb + 1][4] == 'Change Correspondence' and ep[i_cb + 1][6] == 'CTRL+V'
      and i_cl < i_cb < i_sv < i_ci < i_61 < i_fm < i_bf and ep[-1][5] == 'TICHET_INCHIDE' and ep[-1][6] == '{FACTURI}'
      and ep[i_ci][2] == 'FB03' and ep[i_61][2] == 'F.61' and ep[i_fm][2] == ep[i_bf][2] == 'Factura PDF'
      and any(r[3] == 'POPUP' and r[4] == 'Output Parameters' and r[6] == 'OMS_PDF-2-MAIL' for r in ep)
      and any(r[3] == 'POPUP' and r[4] == 'Correspondence selection' for r in ep)
      and _cer <= set(_v) and sum(1 for r in ep if 'DE CONFIRMAT' in r[9]) >= 2)
print(('OK    ' if ok else 'ESUAT ') + 'EP1: F-22 (antet, Item 1, CREDIT_LIMIT dupa ENTER, Item 2), text, ZINV, Save = FACTURA, FB03, F.61 cu {FACTURA}, PDF, binder, tichet%s'
      % ('' if ok else ' -> %r' % dict(tx=i_tx, e1=i_e1, cl=i_cl, cb=i_cb, sv=i_sv, ci=i_ci, f61=i_61, fm=i_fm, bf=i_bf,
                                       lipsa=sorted(_cer - set(_v)), conf=sum(1 for r in ep if 'DE CONFIRMAT' in r[9]))))
if not ok: rau.append('EP1')
# v3.51: ghidul spune ce s-a verificat la prima rulare si ce a ramas DE CONFIRMAT (credit limit, randurile textului)
_g = open(os.path.join(AICI, '..', 'livrabile', 'GHID.md'), encoding='utf-8').read()
_ep1 = _g[_g.find('## EP1 – facturile Spares'):][:12000]
_ep1 = _ep1[:_ep1.find('\n## ', 5)]
# v3.73: numerele de pasi din sectiunea EP1 = numerele din foaia Pasi_EP1 (Nr din EP1.tsv + blocul Tichet)
_conf_ep1 = [int(r[0]) + len(tic) for r in ep if 'DE CONFIRMAT' in r[9]]
_tax_ep1 = [int(r[0]) + len(tic) for r in ep if r[5] == 'TASTE' and r[6] == '{F:Currency|INLOCUIESTE:GBP=TAB;*=TAB*2}']
_po_ep1 = [int(r[0]) + len(tic) for r in ep if r[6] == '{F:Purchase Order Number|TEXT_PO_EP1}']
_cer_ep1 = (['**pasul %d**' % n for n in _conf_ep1]
            + (['pașii %d și %d' % tuple(_tax_ep1)] if len(_tax_ep1) == 2 else ['? Tax Amount / Tax Code'])
            + (['pașii %d și %d din `Pasi_EP1`' % tuple(_po_ep1)] if len(_po_ep1) == 2 else ['? Text F-22'])
            + (['de ex. %d, FACTURA_MAIL' % (int(ep[i_fm][0]) + len(tic))] if i_fm >= 0 else ['? FACTURA_MAIL']))
_lipsa_ep1 = [c for c in _cer_ep1 if c not in _ep1]
ok = ('AFC0003432' not in _ep1 and 'Verificat la prima rulare (21.11.2026)' in _ep1 and len(_conf_ep1) == 4 and not _lipsa_ep1
      and 'Oprește după pasul 62' not in _ep1)
print(('OK    ' if ok else 'ESUAT ') + 'GHID EP1: verificat la prima rulare, raman DE CONFIRMAT pasii %s; numerele ca in foaia Pasi_EP1%s'
      % (', '.join(str(n) for n in _conf_ep1), '' if ok else ' -> lipsesc: %r' % _lipsa_ep1))
if not ok: rau.append('GHID EP1')
# v3.85: Intercompany_EP1 - Item 2 cu blocuri dupa formular (Item 2 = vechiul TAB*13; Item 2 CC = Business Area + Cost Center;
# Item 2 fara CC = direct in Text), FACTURA_MAIL / F.61 cu {FACTURA}, FORMULAR_URMATOR intre FACTURA_MAIL si BINDER_FINAL
def _bloc(nume):
    return [r for r in ep if r[2] == nume]
_i2, _cc, _fcc = _bloc('Item 2'), _bloc('Item 2 CC'), _bloc('Item 2 fara CC')
i_fu = _i(lambda r: r[5] == 'FORMULAR_URMATOR')
i_tv = _i(lambda r: r[6] == '{COD_TVA}')
i_po2 = max((i for i, r in enumerate(ep) if r[6] == '{F:Purchase Order Number|TEXT_PO_EP1}'), default=-1)
ok = (i_tv >= 0 and ep[i_tv + 1][5] == 'TASTE' and ep[i_tv + 1][6] == 'URMATORUL' and ep[i_tv + 1][2] == 'F-22'
      and [(r[3], r[5], r[6]) for r in _i2] == [('-', 'DACA', '{ITEM2_STANDARD}'), ('SAP', 'TASTE', 'TAB*13')]
      and [(r[3], r[5], r[6]) for r in _cc] == [('-', 'DACA', '{BUSINESS_AREA}'), ('SAP', 'TEXT', '{BUSINESS_AREA}'),
                                                 ('SAP', 'TASTE', 'URMATORUL'), ('SAP', 'TEXT', '{F:Cost Centre}'),
                                                 ('SAP', 'TASTE', 'TAB*13')]
      and [(r[3], r[5], r[6]) for r in _fcc] == [('-', 'DACA', '{FARA_BUSINESS_AREA}'), ('SAP', 'TASTE', 'CTRL+TAB SHIFT+TAB*2')]
      and ep.index(_i2[0]) == i_tv + 2 and ep.index(_fcc[-1]) + 1 == i_po2 and ep[i_po2][2] == 'F-22'
      and all(r[4] == 'Add G/L Account Item' for r in _i2 + _cc + _fcc if r[3] == 'SAP')
      and i_fm >= 0 and ep[i_fm][6] == '{FACTURA}' and i_fu == i_fm + 1 and i_bf == i_fu + 1
      and ep[i_fu][3] == '-' and ep[i_fu][2] == 'Factura PDF' and ep[i_bf][6] == '{FACTURI}')
print(('OK    ' if ok else 'ESUAT ') + 'EP1 v3.85: Item 2 / Item 2 CC (1090 + Cost Center) / Item 2 fara CC, {FACTURA} la F.61 si PDF, '
      'FORMULAR_URMATOR inainte de BINDER_FINAL')
if not ok: rau.append('EP1 v3.85')
_ic = os.path.join(AICI, 'sabloane_livrate', 'INTERCOMPANY_EP1.tsv')
_icr = [r for r in csv.reader(open(_ic, encoding='utf-8'), delimiter='\t')] if os.path.exists(_ic) else []
_icc = {r[4]: r[3] for r in _icr if len(r) > 4 and r[1] == 'CAMP'}
ok = (bool(_icr) and any(r[1] == 'SABLON' and r[0] == 'Intercompany_EP1' and 'MOBIL' in r and 'EP1' in r for r in _icr)
      and all(_icc.get(k) for k in ('Customer Number', 'Amount', 'Net', 'VAT', 'Gross', 'Cost Centre', 'General Ledger Code',
                                     'Contact Name at Company', 'SLA Reference', 'Purchase Order Number', 'Invoice Number')))
print(('OK    ' if ok else 'ESUAT ') + 'sablonul Intercompany_EP1 (v3.85): EP1, MOBIL, campurile folosite de pasi%s'
      % ('' if ok else ' -> %r' % sorted(_icc)))
if not ok: rau.append('Intercompany_EP1')
# v3.51 (prima rulare pe AFC0003432, 21.11.2026): Document Texts e al 5-lea DOWN; Information dupa F8 nu apare mereu
_dt = [r for r in ep if r[5] == 'TASTE' and r[6].startswith('ALT+A ')]
_inf = [r for r in ep if r[3] == 'POPUP' and r[4] == 'Information']
ok = (len(_dt) == 1 and _dt[0][6] == 'ALT+A DOWN*5 ENTER' and len(_inf) == 1 and _inf[0][5] == 'TASTE_DACA_APARE'
      and 'DE CONFIRMAT' not in _dt[0][9])
print(('OK    ' if ok else 'ESUAT ') + 'EP1 v3.51: Extras > Document Texts cu DOWN*5, Information optional dupa F8')
if not ok: rau.append('EP1 v3.51')
# v3.58: moneda != GBP (ex. EUR) schimba navigarea in Header Data (TAB*9) si afiseaza "Amount in LC" pe Item 1 si Item 2 (TAB*2)
_lc_hdr = '{F:Currency|INLOCUIESTE:GBP=CTRL+TAB*2 TAB;*=TAB*9}'
_lc_val = '{F:Currency|INLOCUIESTE:GBP=TAB;*=TAB*2}'
ok = [tuple(r[4:7]) for r in ep if r[5] == 'TASTE' and r[6].startswith('{F:Currency|')] == [
    ('Header Data', 'TASTE', _lc_hdr), ('Add Customer Item', 'TASTE', _lc_val), ('Add G/L Account Item', 'TASTE', _lc_val)]
print(('OK    ' if ok else 'ESUAT ') + 'EP1: navigarea GBP si in valuta ramane corecta in antet si pe ambele pozitii')
if not ok: rau.append('EP1 v3.58 Amount in LC')
# v3.98: inainte de ENTER-ul din Header Data, VERIFICA citeste campul Account (clientul tastat), cu reluarea F-22;
# PAUZA 1000 de dinainte nu mai e nevoie (ritmul SAP)
i_v = _i(lambda r: r[5] == 'VERIFICA')
ok = (i_v > 0 and ep[i_v][2:7] == ['F-22', 'SAP', 'Header Data', 'VERIFICA', '{F:Customer Number}|RELUARE:F-22']
      and ep[i_v - 1][5:7] == ['TEXT', '{F:Customer Number}'] and ep[i_v + 1][4:7] == ['Header Data', 'TASTE', 'ENTER']
      and sum(1 for r in ep if r[5] == 'VERIFICA') == 1 and not any(r[5] == 'PAUZA' for r in ep)
      and all(r[2] == 'F-22' for r in ep[:i_v + 1]))
print(('OK    ' if ok else 'ESUAT ') + 'EP1 v3.98: VERIFICA clientul in Account inainte de ENTER (reia F-22 o data), fara PAUZA')
if not ok: rau.append('EP1 v3.98 VERIFICA')
pt_client = next(i for i, r in enumerate(pt) if r[4:7] == [': Overview', 'TASTE', 'ENTER'])
pt_order = next(i for i, r in enumerate(pt) if r[7] == 'COMANDA')
ok = (pt[pt_client + 1][5:9] == ['ASTEAPTA_SCHIMBARE', '1500|0|Partner selection', '', '60']
      and pt[pt_client + 2][4:7] == ['Partner selection', 'TASTE_DACA_APARE', 'ENTER']
      and pt[pt_order + 1][4:6] == ['Overview of Billing Items', 'CONFIRMA_COMANDA']
      and pt[pt_order + 2][7] == 'FACTURA')
print(('OK    ' if ok else 'ESUAT ') + 'PT: asteapta clientul si confirma salvarea comenzii inainte de facturare')
if not ok: rau.append('PT asteptare client si confirmare comanda')
_b3 = open(os.path.join(AICI, 'build_v3.py'), encoding='utf-8').read()
_sh = [open(os.path.join(AICI, f), encoding='utf-8').read() for f in ('build_all.sh', 'build_fara_licenta.sh')]
_s10 = os.path.join(AICI, '..', 'vba', 'Sheet10.cls')
ok = ("('EP1', 'Sheet10', {'SapTitluContine': 'EP1'" in _b3 and all('Sheet9,Sheet10' in t for t in _sh)
      and os.path.exists(_s10) and 'Attribute VB_Name = "Sheet10"' in open(_s10, encoding='latin-1').read())
print(('OK    ' if ok else 'ESUAT ') + 'EP1 livrat: LIVRATE (Sheet10, SapTitluContine EP1), Sheet10.cls, listele de build')
if not ok: rau.append('EP1 livrat')
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
