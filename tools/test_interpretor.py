"""Testul interpretorului (InterpretorLogica.bas): ruleaza modulul in LibreOffice Basic
(VBASupport) pe o inregistrare R3 simulata si verifica propunerea fata de pasii S4 (fost S4HANA).
Foloseste temporar biblioteca Basic a profilului LibreOffice separat (tools/.lo-profile) si o curata la sfarsit.
    python3 tools/test_interpretor.py
"""
import os, sys, subprocess, csv, html
import tempfile
from test_interpretor_util import xba, vb, instaleaza, curata, ruleaza
SCR = tempfile.mkdtemp(prefix='test_interpretor_')
AICI = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(AICI, '..', 'vba', 'InterpretorLogica.bas')
# Modelul fix al testului: pasii S4 din v3.68. Pasii S4 livrati (pasi_S4.tsv) se recalibreaza din foaia
# utilizatorului (v3.69: F8 in VF04 si VF31); testul verifica logica interpretorului, nu calibrarea.
TSV = os.path.join(AICI, 'test_interpretor_model_S4.tsv')
OUT = SCR + '/out.txt'


# 1. modulul de testat
cod = open(SRC, encoding='utf-8').read().replace('\r\n', '\n')
cod = '\n'.join(l for l in cod.split('\n') if not l.startswith('Attribute VB_Name'))
cod = 'Option VBASupport 1\n' + cod

# 2. modelul: pasii S4
rows = [r for r in csv.reader(open(TSV, encoding='utf-8'), delimiter='\t')][1:]
model = []
for i, r in enumerate(rows, 1):
    r = (r + [''] * 10)[:10]
    for c in range(10):
        v = r[c]
        if c in (0, 8) and v.strip().isdigit():
            model.append('    Mo(%d, %d) = %s' % (i, c + 1, v.strip()))
        else:
            model.append('    Mo(%d, %d) = %s' % (i, c + 1, vb(v)))
nM = len(rows)

# 3. inregistrarea R3 simulata
EV = []
def ev(t, tip, fer='', clasa='', titlu='', val='', det='', cap=''):
    EV.append((t, tip, fer, clasa, titlu, val, det, cap))
SID = 'R3P(1)/100 '
def fer(t, titlu, popup=False):
    ev(t, 'FEREASTRA', 'POPUP' if popup else 'SAP', '#32770' if popup else 'SAP_FRONTEND_SESSION',
       (SID if titlu != 'Save As' else '') + titlu)
def taste(t, *k, pas=0.2):
    for x in k:
        ev(t, 'TASTA', val=x, cap='%04d_TASTA_%s.jpg' % (len(EV) + 1, x.replace('/', '_'))); t += pas
    return t
def act(t0, t1):
    ev(t1, 'ACTIVITATE', val='5000 puncte', det=t0)

EASY = 'SAP Easy Access  -  User Menu For Test User'
fer(0, EASY)
taste(1.0, 'CTRL+/'); ev(1.5, 'TEXT', val='/n/RB4R/SD_SO_CR'); taste(2.0, 'ENTER')
fer(2.8, 'Sales Document Creation Tool')
ev(4.0, 'TEXT', val=r'C:\Users\Test\Downloads\MT 820.xlsx'); taste(5.0, 'F8')
fer(16.0, 'Create Sales Orders from File')                 # alt titlu decat in S4, dupa 11 s
taste(18.0, 'CTRL+TAB', 'CTRL+TAB', 'TAB', 'TAB', 'TAB', 'TAB', 'ENTER')   # un TAB in plus
act(19.5, 22.5)                                            # SAP lucreaza 3,3 s
taste(24.0, 'SHIFT+F10'); act(24.1, 24.6)
taste(25.0, *(['DOWN'] * 9), 'ENTER', pas=0.1)
fer(27.5, 'Export as', popup=True)
ev(28.0, 'TEXT', val='MT 820_ORDERS_test'); taste(29.0, 'TAB', 'TAB', 'ENTER')
fer(29.6, 'Save As', popup=True); taste(30.0, 'ENTER')
ev(32.5, 'EXCEL', 'EXCEL', 'XLMAIN', 'MT 820_ORDERS_test - Excel')
fer(33.0, 'Create Sales Orders from File')
taste(34.0, 'F3'); taste(35.0, 'F3')
fer(35.5, 'Sales Document Creation Tool'); taste(36.0, 'F3')
fer(36.6, EASY)
taste(37.0, 'CTRL+/'); ev(37.5, 'TEXT', val='VF04'); taste(38.0, 'ENTER')
fer(38.8, 'Maintain Billing Due List')
taste(39.5, *(['CTRL+TAB'] * 6), 'TAB', 'TAB', 'ENTER', pas=0.1)
fer(40.5, 'Find Variant', popup=True)
ev(41.0, 'CLICK', val='350,200')                           # click in loc de ENTER
fer(41.5, 'Maintain Billing Due List')
taste(42.0, *(['TAB'] * 7), 'ENTER', pas=0.1)
ev(42.8, 'COPIERE', val='114978')
fer(43.0, 'Multiple Selection for SD Document', popup=True)
taste(43.5, 'CTRL+TAB', *(['TAB'] * 7), 'ENTER', pas=0.05); act(44.0, 44.8)
taste(45.0, 'CTRL+TAB', 'ENTER')
fer(45.6, 'Maintain Billing Due List')
taste(46.0, *(['CTRL+TAB'] * 5), 'ENTER', pas=0.05); act(46.4, 47.6)
fer(47.7, 'Information', popup=True); taste(47.8, 'ENTER')
fer(47.95, 'Maintain Billing Due List')
taste(48.0, 'CTRL+TAB', 'TAB', 'TAB', 'ENTER', pas=0.05); act(48.3, 52.5)
taste(53.0, 'F3'); taste(54.0, 'F3')
fer(54.6, EASY)
taste(55.0, 'CTRL+/'); ev(55.5, 'TEXT', val='V.21'); taste(56.0, 'ENTER')
fer(56.8, 'Log of Collective Run')
taste(57.5, *(['TAB'] * 10), pas=0.05)
ev(58.5, 'TEXT', val='11.11.2026')
ev(58.8, 'TEXT', val=' ')                                  # SPACE singur: o bifa
taste(59.0, 'CTRL+TAB', 'CTRL+TAB', 'ENTER'); act(59.7, 60.4)
ev(61.0, 'TASTA', val='DOWN', det=2000)                    # tinuta apasata 2 s
taste(63.0, 'CTRL+TAB', *(['TAB'] * 9), 'ENTER', pas=0.05); act(63.7, 64.3)
taste(65.0, 'SHIFT+F10'); act(65.1, 65.5)                  # R3: fara Choose Layout
act(65.9, 66.0)                                            # schimbare mica, inca in lant
act(69.5, 69.7)                                            # dupa 3,5 s de liniste: nu mai e in lant
taste(71.1, *(['DOWN'] * 8), 'ENTER', pas=0.1)
fer(72.5, 'Export as', popup=True)
ev(73.0, 'TEXT', val='MT 820_INVOICES_test'); taste(74.0, 'ENTER')
fer(74.6, 'Save As', popup=True); taste(75.0, 'ENTER')
ev(77.0, 'EXCEL', 'EXCEL', 'XLMAIN', 'MT 820_INVOICES_test - Excel')
fer(77.5, 'Log of Collective Run')
taste(78.0, 'F3'); taste(79.0, 'F3'); taste(80.0, 'F3')
fer(80.6, EASY)
ev(81.0, 'STOP')

evl = []
for i, e in enumerate(EV, 1):
    for c, v in enumerate(e, 1):
        if c in (1,) or (c == 6 and isinstance(v, (int, float))) or (c == 7 and isinstance(v, (int, float))):
            evl.append('    E(%d, %d) = %s' % (i, c, repr(float(v))))
        else:
            evl.append('    E(%d, %d) = %s' % (i, c, vb(v)))

test = '''Option VBASupport 1
Option Explicit

Sub Main()
    Dim E(1 To %(nE)d, 1 To 8) As Variant
    Dim Mo(1 To %(nM)d, 1 To 10) As Variant
    Dim acum(1 To 4) As Variant
    Dim P As Variant, cfg As Variant
    Dim nP As Long, nCfg As Long, i As Long, c As Long
    Dim rez As String, linie As String
    Dim f As Integer

    On Error GoTo Eroare
    f = FreeFile
    Open "%(out)s" For Output As #f
    Print #f, "PORNIT"
%(ev)s
%(model)s
    acum(1) = "SAP_FRONTEND_SESSION"
    acum(2) = "#32770"
    acum(3) = 20
    acum(4) = 10
    Print #f, "DATE GATA"
    Interpreteaza E, %(nE)d, Mo, %(nM)d, DateSerial(2026, 11, 11), acum, P, nP, cfg, nCfg, rez
    Print #f, "REZUMAT" & Chr(9) & rez
    For i = 1 To nP
        linie = "PAS"
        For c = 1 To 20
            linie = linie & Chr(9) & CStr(P(i, c))
        Next c
        Print #f, linie
    Next i
    For i = 1 To nCfg
        Print #f, "CFG" & Chr(9) & cfg(i, 1) & Chr(9) & cfg(i, 2) & Chr(9) & cfg(i, 3)
    Next i
    Print #f, "SFARSIT"
    Close #f
    Exit Sub
Eroare:
    Print #f, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #f
End Sub
''' % dict(nE=len(EV), nM=nM, ev='\n'.join(evl), model='\n'.join(model), out=OUT)
instaleaza({}, {'InterpretorLogica': cod, 'TestInterpretor': test})

if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestInterpretor.Main', 150)
curata(['InterpretorLogica', 'TestInterpretor'])
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-2000:], r.stderr[-2000:])
    sys.exit(1)
out = open(OUT, encoding='latin-1').read()
pasi = [l.split('\t') for l in out.splitlines() if l.startswith('PAS\t')]
cfg = {l.split('\t')[1]: l.split('\t')[2] for l in out.splitlines() if l.startswith('CFG\t')}
def pas(nr):
    return pasi[nr - 1]
verificari = [
    ('66 de pasi (modelul S4 are din v3.34 Tichet inchidere, din v3.45 Output VF31)', len(pasi) == 66 and pas(66)[7] == 'F3|5' and pas(58)[7] == '{FACTURI}'),
    ('pasul 6: TAB in plus din inregistrare', pas(6)[7] == 'CTRL+TAB*2 TAB*4 ENTER' and pas(6)[8] == 'COMANDA'),
    ('pasul 6: titlul nou din R3', pas(6)[5] == 'Create Sales Orders from File'),
    ('pasul 4: {CALE_FISIER}', pas(4)[7] == '{CALE_FISIER}'),
    ('pasul 11: nume export din model', pas(11)[7] == '{NUME_FISIER}_ORDERS_{STAMP}'),
    ('pasul 15: F3 pana la Easy Access', pas(15)[6] == 'TASTE_PANA_LA' and pas(15)[7] == 'F3|5'),
    ('pasul 20: click -> VERIFICA cu tastele modelului', pas(20)[7] == 'ENTER' and pas(20)[12] == 'VERIFICA'),
    ('pasul 28: popup nou din R3', pas(28)[5] == 'Information' and pas(28)[11] == 'inregistrare'),
    ('pasul 36: {AZI}', pas(36)[7] == '{AZI}'),
    ('pasul 37: SPACE singur devine tasta', pas(37)[7] == 'SPACE CTRL+TAB*2 ENTER'),
    ('pasul 39: tasta tinuta -> numarul din model', pas(39)[7].startswith('DOWN*50')),
    ('pasii 41-44 (layout) dezactivati', all(pas(n)[2] == 'NU' for n in (41, 42, 43, 44))),
    ('pasul 46: miscarea tarzie nu conteaza', pas(46)[14] == '1'),
    ('pasul 6: captura primei taste', pas(6)[20].endswith('_TASTA_CTRL+TAB.jpg')),
    ('pasul 2: text fara captura (nu are)', pas(2)[20] == ''),
    ('SID R3P', cfg.get('SapTitluContine') == 'R3P'),
    ('TimeoutSec 22', cfg.get('TimeoutSec') == '22'),
]
rau = [n for n, ok in verificari if not ok]
for n, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + n)
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
