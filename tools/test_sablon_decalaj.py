"""Regula randurilor mutate (v3.46): SablonLogica.DecalajeEtichete / DecalajCamp / ComparaEtichete pe un formular
"Commercial Spares" sintetic (doar etichetele formularului si valori inventate), in LibreOffice Basic."""
import os, sys, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(tempfile.gettempdir(), 'robot_sap_test_decalaj.txt')
COL = {c: i for i, c in enumerate('ABCDEFGHIJKLMNOPQ', 1)}
# etichetele sablonului (varianta standard, 201 randuri)
ET = [(4, 'B', 'Customer Number'), (6, 'B', 'Invoice Address'), (13, 'B', 'Shipping Address'),
      (19, 'B', 'General Ledger Code'), (22, 'B', 'Description'), (22, 'C', 'Part No.'), (22, 'D', 'Quantity'),
      (22, 'E', 'Commodity Code'), (22, 'F', 'Weight (kg)'), (22, 'G', 'Value'), (22, 'H', 'Totals'),
      (183, 'G', 'Grand Total'), (185, 'D', 'Currency'), (186, 'D', 'Net'), (187, 'D', 'VAT'), (188, 'D', 'Gross'),
      (190, 'B', 'Contact Name at Company'), (192, 'B', 'Purchase Order Number'), (194, 'B', 'General Text')]
VAL = [(4, 'C', 'C0001'), (23, 'B', 'Item A'), (23, 'D', 1), (181, 'B', 'Freight'), (181, 'H', 10),
       (192, 'C', 'PO-0001'), (185, 'E', 'GBP')]


def foaie(decalaj=0, de_la=30, schimba=None, extra=()):
    """Celulele foii: randurile >= de_la mutate cu decalaj; schimba = {(r, col): (r2, col2)}; extra = celule in plus."""
    cel = {}
    for r, c, t in ET + VAL:
        r2 = r + decalaj if r >= de_la else r
        r2, c2 = (schimba or {}).get((r, c), (r2, c))
        cel[(r2, COL[c2])] = t
    for r, c, t in extra:
        cel[(r, COL[c])] = t
    return cel


VARIANTE = {
    'standard': foaie(),
    'plus2': foaie(2),
    'minus2': foaie(-2),
    'vat_dublu': foaie(2, extra=[(60, 'D', 'VAT')]),
    'alta_coloana': foaie(2, schimba={(185, 'D'): (187, 'C')}),
    'ordine_stricata': foaie(0, schimba={(185, 'D'): (186, 'D'), (186, 'D'): (185, 'D')}),
    'plus159': foaie(159),            # tabel mult mai lung: subsolul la randurile 342-353
}
# v3.57: Chargeable MOBIL (randuri mutate dupa Invoice To si dupa Text Description)
ET_CHG = [(2, 'A', 'Thermotechnology'), (6, 'E', 'Invoice Number:'), (9, 'D', 'Invoice Request Form'),
          (12, 'A', 'Account Number: (if app.)'), (15, 'A', 'Invoice To:'), (23, 'A', 'Contact Name/Reference No:'),
          (25, 'A', 'General Ledger Code:'), (27, 'A', 'Cost Centre:'), (30, 'B', 'Net Amount'),
          (31, 'B', 'VAT'), (32, 'B', 'Gross Amount'), (35, 'A', 'Text/Description to be entered on Invoice:'),
          (48, 'A', 'SAP Text:'), (54, 'A', 'Invoice requested by:'), (58, 'A', 'Department:'),
          (61, 'A', 'Line Manager/Director:')]
CHG_CEL = {(r + (3 if r >= 23 else 0) + (2 if r >= 48 else 0), COL[c]): t for r, c, t in ET_CHG}
NR, NC = 380, 17


def lit(v):
    return str(v) if isinstance(v, int) else vb(v)


cod = ['Option VBASupport 1', 'Option Explicit', 'Private V(1 To %d, 1 To %d) As Variant' % (NR, NC), '',
       'Private Sub Goleste()', '    Dim r As Long, c As Long',
       '    For r = 1 To %d: For c = 1 To %d: V(r, c) = Empty: Next c: Next r' % (NR, NC), 'End Sub', '']
for nume, cel in VARIANTE.items():
    cod += ['Private Sub Umple_%s()' % nume, '    Goleste'] + \
           ['    V(%d, %d) = %s' % (r, c, lit(t)) for (r, c), t in sorted(cel.items())] + ['End Sub', '']
cod += ['Private Sub Umple_chg_mutat()', '    Goleste'] + \
       ['    V(%d, %d) = %s' % (r, c, lit(t)) for (r, c), t in sorted(CHG_CEL.items())] + ['End Sub', '']
cod += ['Sub Main()', '    Dim f As Integer, et() As Variant, etC() As Variant, dec() As Long, i As Long, ok As Boolean',
        '    Dim nPe As Long, nMut As Long, dif As String, st As String',
        '    ReDim et(1 To %d, 1 To 3)' % len(ET),
        '    ReDim etC(1 To %d, 1 To 3)' % len(ET_CHG)]
for i, (r, c, t) in enumerate(ET, 1):
    cod.append('    et(%d, 1) = %d: et(%d, 2) = %d: et(%d, 3) = %s' % (i, r, i, COL[c], i, vb(t)))
for i, (r, c, t) in enumerate(ET_CHG, 1):
    cod.append('    etC(%d, 1) = %d: etC(%d, 2) = %d: etC(%d, 3) = %s' % (i, r, i, COL[c], i, vb(t)))
cod += ['    f = FreeFile', '    Open %s For Output As #f' % vb(OUT), '    On Error GoTo Eroare']
for nume in VARIANTE:
    cod += ['    Umple_%s' % nume,
            '    st = SablonLogica.ComparaEtichete(V, %d, %d, et, %d, nPe, nMut, dif, True)' % (NR, NC, len(ET)),
            '    Print #f, %s & Chr(9) & SablonLogica.ComparaEtichete(V, %d, %d, et, %d, nPe, nMut, dif)' % (vb(nume + '_strict'), NR, NC, len(ET)),
            '    ok = SablonLogica.DecalajeEtichete(V, %d, %d, et, %d, dec)' % (NR, NC, len(ET)),
            '    Print #f, %s & Chr(9) & st & Chr(9) & CStr(ok) & Chr(9) & SablonLogica.DecalajCamp(4, et, %d, dec) & Chr(9) & '
            'SablonLogica.DecalajCamp(25, et, %d, dec) & Chr(9) & SablonLogica.DecalajCamp(181, et, %d, dec) & Chr(9) & '
            'SablonLogica.DecalajCamp(192, et, %d, dec)' % (vb(nume), len(ET), len(ET), len(ET), len(ET))]
cod += ['    Umple_chg_mutat',
        '    st = SablonLogica.ComparaEtichete(V, %d, %d, etC, %d, nPe, nMut, dif, True)' % (NR, NC, len(ET_CHG)),
        '    ok = SablonLogica.DecalajeEtichete(V, %d, %d, etC, %d, dec)' % (NR, NC, len(ET_CHG)),
        '    Print #f, "chg_mutat" & Chr(9) & st & Chr(9) & CStr(ok) & Chr(9) & SablonLogica.DecalajCamp(6, etC, %d, dec) & Chr(9) & '
        'SablonLogica.DecalajCamp(29, etC, %d, dec) & Chr(9) & SablonLogica.DecalajCamp(35, etC, %d, dec) & Chr(9) & '
        'SablonLogica.DecalajCamp(48, etC, %d, dec)' % (len(ET_CHG), len(ET_CHG), len(ET_CHG), len(ET_CHG))]
cod += ['    Close #f', '    Exit Sub', 'Eroare:', '    Print #f, "EROARE " & Err.Number & ": " & Err.Description',
        '    Close #f', 'End Sub']

instaleaza({'SablonLogica': os.path.join(AICI, '..', 'vba', 'SablonLogica.bas')}, {'TestDecalaj': '\n'.join(cod)})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestDecalaj.Main', 150)
curata(['SablonLogica', 'TestDecalaj'])
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-1500:], r.stderr[-1500:])
    sys.exit(1)
rez = {l.split('\t')[0]: l.split('\t')[1:] for l in open(OUT, encoding='latin-1').read().splitlines()}
if any(k.startswith('EROARE') for k in rez):
    print(rez)
#           stare        ordine  camp4 camp25 camp181 camp192
ASTEPTAT = {
    'standard':        ['RECUNOSCUT', 'True', '0', '0', '0', '0'],
    'plus2':           ['RECUNOSCUT', 'True', '0', '0', '2', '2'],
    'minus2':          ['RECUNOSCUT', 'True', '0', '0', '-2', '-2'],
    'vat_dublu':       ['RECUNOSCUT', 'True', '0', '0', '2', '2'],
    'plus159':         ['RECUNOSCUT', 'True', '0', '0', '159', '159'],
    'alta_coloana':    None,   # nu RECUNOSCUT
    'ordine_stricata': None,   # nu RECUNOSCUT
    'chg_mutat':       ['RECUNOSCUT', 'True', '0', '3', '3', '5'],
}
# fara MOBIL (PPT, POE, S4): strict ca inainte
STRICT = {'standard_strict': 'RECUNOSCUT', 'plus2_strict': 'VARIANTA', 'minus2_strict': 'VARIANTA'}
esuate = 0
for nume, ast in ASTEPTAT.items():
    got = rez.get(nume)
    bine = got is not None and (got[:6] == ast if ast else got[0] != 'RECUNOSCUT')
    print('%-6s %-16s %s' % ('OK' if bine else 'ESUAT', nume, '' if bine else '-> %s (asteptat %s)' % (got, ast or 'nu RECUNOSCUT')))
    esuate += not bine
for nume, ast in STRICT.items():
    got = rez.get(nume, ['?'])[0]
    bine = got == ast
    print('%-6s %-16s %s' % ('OK' if bine else 'ESUAT', nume, '' if bine else '-> %s (asteptat %s)' % (got, ast)))
    esuate += not bine
print('TOATE TESTELE AU TRECUT' if not esuate else '%d TESTE AU ESUAT' % esuate)
sys.exit(1 if esuate else 0)
