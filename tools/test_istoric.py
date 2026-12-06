"""Testul interpretorului pe o inregistrare "facuta de mana" cu problemele vazute la PPT (v3.9):
lista de istoric a SAP (TypeAheadPopup) care rupe textul, litere inversate la citire, cod de
tranzactie tastat direct in SAP Easy Access, salt automat in campul urmator (URMATORUL),
dublu-click, comanda din meniu (Sales document > Billing), salvare cu click, numar copiat
cu Ctrl+C (CITESTE), ocoluri de TAB, click in afara ferestrei si model ales gresit (S4).
Ruleaza SablonLogica.bas + InterpretorLogica.bas in LibreOffice Basic (VBASupport), cu
formularul anonimizat din fixtures/formular_ppt_test.json si pasii S4 ca model.
    python3 tools/test_istoric.py [--arata]
"""
import os, sys, json, csv, subprocess, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_istoric_')
OUT = SCR + '/out.txt'
FIX = json.load(open(os.path.join(AICI, 'fixtures', 'formular_ppt_test.json'), encoding='utf-8'))
NR, NC = FIX['nR'], FIX['nC']

def lit(t, v):
    if t == 's':
        return vb(v)
    if t == 'n':
        return repr(float(v)) if isinstance(v, float) and v != int(v) else str(int(v))
    if t == 'd':
        y, m, d = v.split('-')
        return 'DateSerial(%d, %d, %d)' % (int(y), int(m), int(d))
    return 'Empty'

celule = []
for r, c, t, v, f, b, dv, g, ar, ac in FIX['cells']:
    if t:
        celule.append('    V(%d, %d) = %s' % (r, c, lit(t, v)))
    if f:
        celule.append('    F(%d, %d) = True' % (r, c))
    if not b:
        celule.append('    B(%d, %d) = False' % (r, c))
    if dv:
        celule.append('    DV(%d, %d) = True' % (r, c))
    if g:
        celule.append('    G(%d, %d) = True' % (r, c))
    if (ar, ac) != (r, c):
        celule.append('    AR(%d, %d) = %d: AC(%d, %d) = %d' % (r, c, ar, r, c, ac))

# modelul ales "din greseala": pasii S4 (alt flux: /RB4R + VF04 + V.21)
rows = [r for r in csv.reader(open(os.path.join(AICI, 'pasi_S4.tsv'), encoding='utf-8'), delimiter='\t')][1:]
model = []
for i, r in enumerate(rows, 1):
    r = (r + [''] * 10)[:10]
    for c in range(10):
        x = r[c]
        if c in (0, 8) and x.strip().isdigit():
            model.append('    Mo(%d, %d) = %s' % (i, c + 1, x.strip()))
        else:
            model.append('    Mo(%d, %d) = %s' % (i, c + 1, vb(x)))
NM = len(rows)

# inregistrarea (ca in v3.8: lista de istoric apare ca fereastra separata)
EV = []
def ev(t, tip, fer='', clasa='', titlu='', val='', det='', cap=''):
    EV.append((t, tip, fer, clasa, titlu, val, det, cap))
SID = 'PPT(1)/011 '
LISTA = 'Afx:5F770000:0:00010003:00900010:00000000'
def fer(t, titlu, popup=False):
    ev(t, 'FEREASTRA', 'POPUP' if popup else 'SAP', '#32770' if popup else 'SAP_FRONTEND_SESSION', SID + titlu)
def lista(t):
    ev(t, 'FEREASTRA', 'SAP', LISTA, 'TypeAheadPopup')
def in_lista(t, tip, val):
    ev(t, tip, 'SAP', LISTA, 'TypeAheadPopup', val)
def taste(t, *k, pas=0.2):
    for x in k:
        ev(t, 'TASTA', val=x); t += pas
    return t
def act(t0, t1):
    ev(t1, 'ACTIVITATE', val='5000 puncte', det=t0)

EASY = 'SAP Easy Access  -  User Menu For Test User'
INIT = 'Create Sales Order: Initial Screen'
OVW = 'Create Debt memo revenue OH: Overview'
HDR = 'Create Debt memo revenue OH: Header Data'
ITM = 'Create Debt memo revenue OH: Item Data'
fer(0, EASY)
ev(1.0, 'TEXT', val='va01'); taste(1.5, 'ENTER')                        # fara CTRL+/
fer(2.5, INIT)
ev(3.0, 'TEXT', val='zla3'); taste(3.5, 'CTRL+A')                      # SAP a sarit singur in Sales Organization
ev(4.0, 'TEXT', val='0'); act(4.0, 4.1); lista(4.1); in_lista(4.2, 'TEXT', '060')
fer(5.0, INIT); taste(5.0, 'TAB')
ev(5.5, 'TEXT', val='20'); taste(6.0, 'TAB')
ev(6.5, 'TEXT', val='ew'); taste(7.0, 'ENTER')
fer(8.0, OVW)
lista(9.0); in_lista(9.0, 'TEXT', '090001')                            # 900001 citit inversat
fer(9.5, OVW); taste(9.5, 'TAB', 'TAB', 'TAB', 'TAB', 'TAB')
ev(11.0, 'TEXT', val='4500000001'); taste(11.5, 'TAB', 'TAB', 'TAB', 'ENTER')
fer(12.5, 'Partner selection', popup=True); taste(13.0, 'ENTER')
fer(13.5, HDR)
taste(14.0, 'DOWN', 'DOWN', 'DOWN', 'DOWN', 'F4'); ev(15.0, 'TEXT', val='sgk'); taste(15.5, 'ENTER')
taste(16.0, *(['TAB'] * 25), 'CTRL+TAB', 'CTRL+TAB', pas=0.1)          # ocol
taste(20.0, 'RIGHT', 'RIGHT', 'RIGHT', 'RIGHT', 'RIGHT', 'ENTER')
fer(21.0, 'Cost center', popup=True)
ev(21.5, 'TEXT', val='1'); lista(21.6); in_lista(21.7, 'TEXT', '2345')
fer(22.0, 'Cost center', popup=True); taste(22.0, 'ENTER')
fer(22.5, HDR); taste(23.0, 'F3')
fer(23.5, OVW)
taste(24.0, 'TAB'); ev(24.5, 'TEXT', val='F01S1600AC'); taste(25.0, 'TAB')
ev(25.5, 'TEXT', val='1'); taste(26.0, 'ENTER'); act(26.0, 27.3)
ev(28.0, 'CLICK', val='156,372'); ev(28.2, 'CLICK', val='156,372')    # dublu-click
fer(28.8, ITM)
taste(29.0, *(['CTRL+TAB'] * 5), 'RIGHT', 'RIGHT', 'ENTER', pas=0.1); act(30.0, 30.4)
taste(31.0, 'TAB', 'TAB', 'DOWN', 'DOWN'); ev(32.0, 'TEXT', val='0540')
taste(33.0, *(['CTRL+TAB'] * 7), 'RIGHT', 'RIGHT', 'ENTER', pas=0.1); act(34.2, 34.6)
ev(35.0, 'TEXT', val='ZR03'); ev(35.5, 'TEXT', val='1319,2'); taste(36.0, 'ENTER')   # ZR03 umple CnTy
taste(37.0, *(['CTRL+TAB'] * 5), 'RIGHT', 'RIGHT', 'RIGHT', 'ENTER', pas=0.1)
ev(38.0, 'TEXT', val='PT Leistung Q2/3'); act(39.0, 39.2)                # pauza: inregistrarea rupe textul
ev(42.0, 'TEXT', val='.26 _Invoicing to DC for PO 4500000001')
taste(45.0, 'ENTER', 'ENTER'); ev(45.5, 'TEXT', val='Our contact:'); taste(46.0, 'ENTER')
ev(46.5, 'TEXT', val='Muster Erika (GH-IJ/KL)'); taste(47.0, 'CTRL+TAB')
ev(48.0, 'CLICK', val='99,8'); ev(49.0, 'CLICK', val='133,205')        # Sales document > Billing
fer(50.0, 'De. Memo revenue OH  (ZLA3) Create: Overview of Billing Items')
ev(51.0, 'CLICK', val='183,81')                                         # discheta
fer(52.0, 'Create Billing Document')
ev(53.0, 'CLICK', val='209,83')                                         # Change -> VF02
fer(53.5, 'Change Billing Document')
taste(54.0, 'CTRL+C'); ev(54.1, 'COPIERE', val='505000001')
ev(55.0, 'CLICK', val='14,41')
fer(55.5, EASY)
ev(56.0, 'CLICK', val='-1753,466')                                      # butonul Stop, pe alt monitor
ev(56.5, 'STOP')

evl = []
for i, e in enumerate(EV, 1):
    for c, x in enumerate(e, 1):
        if c == 1:
            evl.append('    E(%d, 1) = %s' % (i, repr(float(x))))
        elif c == 7 and x != '':
            evl.append('    E(%d, 7) = %s' % (i, repr(float(x))))
        else:
            evl.append('    E(%d, %d) = %s' % (i, c, vb(str(x))))

test = r'''Option VBASupport 1
Option Explicit

Private V(1 To %(nR)d, 1 To %(nC)d) As Variant
Private F(1 To %(nR)d, 1 To %(nC)d) As Variant
Private B(1 To %(nR)d, 1 To %(nC)d) As Variant
Private DV(1 To %(nR)d, 1 To %(nC)d) As Variant
Private G(1 To %(nR)d, 1 To %(nC)d) As Variant
Private AR(1 To %(nR)d, 1 To %(nC)d) As Variant
Private AC(1 To %(nR)d, 1 To %(nC)d) As Variant

Private Sub Umple()
    Dim r As Long, c As Long
    For r = 1 To %(nR)d
        For c = 1 To %(nC)d
            V(r, c) = Empty
            F(r, c) = False
            B(r, c) = True
            DV(r, c) = False
            G(r, c) = False
            AR(r, c) = r
            AC(r, c) = c
        Next c
    Next r
%(celule)s
End Sub

Sub Main()
    Dim fis As Integer
    Dim campuri As Variant, etichete As Variant
    Dim nCampuri As Long, nEtichete As Long
    Dim C() As Variant, nC As Long
    Dim E(1 To %(nE)d, 1 To 8) As Variant
    Dim Mo(1 To %(nM)d, 1 To 10) As Variant
    Dim acum(1 To 4) As Variant
    Dim P As Variant, cfg As Variant, nP As Long, nCfg As Long, rezumat As String
    Dim i As Long, k As Long, r As Long, cc As Long, linie As String

    fis = FreeFile
    Open "%(out)s" For Output As #fis
    On Error GoTo Eroare
    Umple
    SablonLogica.AnalizeazaFoaie V, F, B, DV, G, AR, AC, %(nR)d, %(nC)d, campuri, nCampuri, etichete, nEtichete
    ReDim C(1 To nCampuri, 1 To 4)
    For i = 1 To nCampuri
        r = campuri(i, 2)
        cc = campuri(i, 3)
        If Not IsEmpty(V(r, cc)) Then
            nC = nC + 1
            C(nC, 1) = campuri(i, 1)
            C(nC, 2) = V(r, cc)
            C(nC, 3) = ""
            C(nC, 4) = campuri(i, 1) & " (" & SablonLogica.Adresa(r, cc) & ")"
        End If
    Next i
%(ev)s
%(model)s
    acum(1) = "SAP_FRONTEND_SESSION"
    acum(2) = "#32770"
    acum(3) = 10
    acum(4) = 30
    InterpretorLogica.SeteazaCampuri C, nC, "PT-Charging_Formular_06.11.2026"
    InterpretorLogica.Interpreteaza E, %(nE)d, Mo, %(nM)d, DateSerial(2026, 11, 12), acum, P, nP, cfg, nCfg, rezumat
    Print #fis, "REZ" & Chr(9) & rezumat
    Print #fis, "MODEL" & Chr(9) & InterpretorLogica.ModelIgnorat()
    For i = 1 To nP
        linie = "PAS"
        For k = 1 To 22
            linie = linie & Chr(9) & Replace(Replace(CStr(P(i, k)), Chr(13), " "), Chr(10), " ")
        Next k
        Print #fis, linie
    Next i
    For i = 1 To nCfg
        Print #fis, "CFG" & Chr(9) & cfg(i, 1) & Chr(9) & cfg(i, 2) & Chr(9) & cfg(i, 3)
    Next i
    Print #fis, "SFARSIT"
    Close #fis
    Exit Sub
Eroare:
    Print #fis, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #fis
End Sub
''' % dict(nR=NR, nC=NC, celule='\n'.join(celule), nE=len(EV), ev='\n'.join(evl), nM=NM, model='\n'.join(model), out=OUT)

module = ['SablonLogica', 'InterpretorLogica', 'TestIstoric']
instaleaza({'SablonLogica': os.path.join(AICI, '..', 'vba', 'SablonLogica.bas'),
            'InterpretorLogica': os.path.join(AICI, '..', 'vba', 'InterpretorLogica.bas')}, {'TestIstoric': test})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestIstoric.Main', 200)
curata(module)
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-2000:], r.stderr[-2000:])
    sys.exit(1)
brut = open(OUT, 'rb').read()
try:
    out = brut.decode('utf-8')
except UnicodeDecodeError:
    out = brut.decode('latin-1')
linii = [l.split('\t') for l in out.splitlines()]
pasi = [l for l in linii if l[0] == 'PAS']
cfg = {l[1]: l[2] for l in linii if l[0] == 'CFG'}
rez = ([l[1] for l in linii if l[0] == 'REZ'] or [''])[0]
if '--arata' in sys.argv or any(l[0].startswith('EROARE') for l in linii):
    print(out)
# coloane: 1 Nr 2 Activ 3 Bloc 4 Fereastra 5 Titlu 6 Actiune 7 Valoare 8 Creeaza 9 Timeout 10 Obs 11 Sursa 12 Verifica
def gaseste(act, val):
    return [p for p in pasi if p[6] == act and p[7] == val]
def unul(act, val):
    g = gaseste(act, val)
    return g[0] if g else ['?'] * 23
def dupa(p):
    i = pasi.index(p)
    return pasi[i + 1] if i + 1 < len(pasi) else ['?'] * 23
valori = [p[7] for p in pasi]
verificari = [
    ('modelul S4 lasat deoparte (alte tranzactii)', rez.startswith('Fara model: modelul are alte tranzactii')),
    ('va01 tastat direct -> CTRL+/ si /nVA01', pasi[0][7] == 'CTRL+/' and pasi[1][7] == '/nVA01' and pasi[1][3] == 'VA01'),
    ('dupa ZLA3: URMATORUL CTRL+A', dupa(unul('TEXT', '{F:Auftragsart}'))[7] == 'URMATORUL CTRL+A'),
    ('0 + 060 din lista -> Verkaufsorganisation', any(v.startswith('{F:Verkaufsorganisation|') for v in valori)),
    ('TAB dupa textul cu lista: VERIFICA', any(p[7] == 'TAB' and p[12] == 'VERIFICA' and 'lista de istoric' in p[10] for p in pasi)),
    ('090001 citit inversat -> Auftraggeber (AG)', unul('TEXT', '{F:Auftraggeber (AG)|PARANTEZE}')[12] == 'VERIFICA'
        and 'inversate' in unul('TEXT', '{F:Auftraggeber (AG)|PARANTEZE}')[10]),
    ('1 + 2345 din lista -> centrul de cost', any(p[6] == 'TEXT' and p[4] == 'POPUP' and p[7].startswith('{F:Sender-CO-Objekt') for p in pasi)),
    ('nicio fereastra TypeAheadPopup in pasi', not any('TypeAheadPopup' in p[5] for p in pasi)),
    ('lista nu ajunge in SapClase', 'Afx' not in cfg.get('SapClase', '')),
    ('rezumatul spune de lista de istoric', 'Lista de istoric a SAP a aparut de 3 ori' in rez),
    ('ocolul de TAB-uri e marcat', any(p[12] == 'VERIFICA' and 'ocol?' in p[10] for p in pasi)),
    ('dublu-click -> F2', any(p[7] == 'F2' and 'dublu-click' in p[10] for p in pasi)),
    ('ZR03 apoi pret: URMATORUL intre ele', dupa(unul('TEXT', 'ZR03'))[7] == 'URMATORUL'),
    ('textul rupt la pauza -> lipit, din formular', len(gaseste('TEXT', '{F:Detaillierte Leistungsbeschreibung}')) == 1),
    ('meniul Sales document > Billing: un pas, COMANDA', any(p[8] == 'COMANDA' and 'meniu' in p[10] and p[3] == 'VA01' for p in pasi)),
    ('click pe discheta in VF01 -> CTRL+S, FACTURA', any(p[7].startswith('CTRL+S') and p[8] == 'FACTURA' and p[3] == 'VF01' for p in pasi)),
    ('click spre VF02: nota cu /nVF02', any('/nVF02' in p[10] for p in pasi)),
    ('Ctrl+C pe factura in VF02 -> CITESTE FACTURA', any(p[6] == 'CITESTE' and p[7] == 'FACTURA' and p[3] == 'VF02' for p in pasi)),
    ('click in afara ferestrei ignorat', not any('-1753' in p[10] for p in pasi)),
    ('Werk -> primul cuvant', any(v.startswith('{F:Werk/Organisation|') for v in valori)),
    ('SID PPT', cfg.get('SapTitluContine') == 'PPT'),
]
rau = [n for n, ok in verificari if not ok]
for n, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + n)
print([rez])
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
