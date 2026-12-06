"""Testul "invata sistem nou" cu un formular (PPT Manual): VA01 + VF01 facute de mana, fara model.
Ruleaza SablonLogica.bas + InterpretorLogica.bas in LibreOffice Basic (VBASupport):
campurile vin din formularul de test (fixtures/formular_ppt_test.json, valori anonimizate),
inregistrarea e simulata. Verifica legarea textelor de campuri ({F:...}), blocurile pe
tranzactii, Creeaza la salvare si dezactivarea numarului de comanda tastat in VF01.
    python3 tools/test_formular.py [--arata]
"""
import os, sys, json, subprocess, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_formular_')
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

# inregistrarea: VA01 (comanda) si VF01 (factura) pe sistemul PPT, valori din formular
EV = []
def ev(t, tip, fer='', clasa='', titlu='', val='', det='', cap=''):
    EV.append((t, tip, fer, clasa, titlu, val, det, cap))
SID = 'PPT(1)/011 '
def fer(t, titlu):
    ev(t, 'FEREASTRA', 'SAP', 'SAP_FRONTEND_SESSION', SID + titlu)
def taste(t, *k, pas=0.2):
    for x in k:
        ev(t, 'TASTA', val=x); t += pas
    return t
def act(t0, t1):
    ev(t1, 'ACTIVITATE', val='5000 puncte', det=t0)

EASY = 'SAP Easy Access  -  User Menu For Test User'
G20 = 'PT Leistung Q2/3.26 _Invoicing to DC for PO 4500000001'
fer(0, EASY)
taste(1.0, 'CTRL+/'); ev(1.5, 'TEXT', val='/nVA01'); taste(2.0, 'ENTER')
fer(3.0, 'Create Sales Documents')
ev(3.5, 'TEXT', val='ZLA3'); taste(4.0, 'TAB')
ev(4.5, 'TEXT', val='0060'); taste(5.0, 'TAB')
ev(5.5, 'TEXT', val='10'); taste(6.0, 'TAB')
ev(6.5, 'TEXT', val='00'); taste(7.0, 'ENTER')
fer(8.5, 'Create Standard Order: Overview')
ev(9.0, 'TEXT', val='900001'); taste(9.5, 'TAB')
ev(10.0, 'COPIERE', val=G20 + '\r\n')
ev(10.5, 'LIPIRE', val=G20 + '\r\n'); taste(11.0, 'TAB', 'TAB')
ev(12.0, 'EXCEL', 'EXCEL', 'XLMAIN', 'PT-Charging_Formular_06.11.2026.xlsx - Excel')     # formularul de intrare
ev(13.0, 'COPIERE', val='F01S1600AC\r\n')
fer(14.0, 'Create Standard Order: Overview')
ev(14.5, 'LIPIRE', val=''); taste(15.0, 'TAB')
ev(15.5, 'TEXT', val='1'); taste(16.0, 'TAB')
ev(16.5, 'TEXT', val='1319,2'); taste(17.0, 'ENTER')
act(17.1, 18.6)
taste(19.0, 'CTRL+S'); act(19.1, 21.0)
fer(21.2, 'Create Sales Documents')
taste(22.0, 'F3'); fer(22.6, EASY)
taste(23.0, 'CTRL+/'); ev(23.5, 'TEXT', val='/nVF01'); taste(24.0, 'ENTER')
fer(25.0, 'Create Billing Document')
ev(25.5, 'TEXT', val='12345678'); taste(26.0, 'TAB')                                    # comanda creata
ev(26.5, 'TEXT', val='06.11.2026'); taste(27.0, 'ENTER')                                # data din formular
fer(28.5, 'Invoice (F2) Create: Overview of Billing Items')
taste(29.0, 'CTRL+S'); act(29.1, 31.0)
fer(31.2, 'Create Billing Document')
taste(32.0, 'F3'); fer(32.6, EASY)
ev(33.0, 'STOP')

evl = []
for i, e in enumerate(EV, 1):
    for c, x in enumerate(e, 1):
        if c == 1:
            evl.append('    E(%d, 1) = %s' % (i, repr(float(x))))
        elif c == 7 and x != '':
            evl.append('    E(%d, 7) = %s' % (i, repr(float(x))))
        else:
            evl.append('    E(%d, %d) = %s' % (i, c, vb(str(x).replace('\r\n', '" & Chr(13) & Chr(10) & "'))))
evl = [l.replace('"" & Chr(13) & Chr(10) & ""', '" & Chr(13) & Chr(10) & "') for l in evl]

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
    Dim Mo(1 To 1, 1 To 10) As Variant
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
    acum(1) = "SAP_FRONTEND_SESSION"
    acum(2) = "#32770"
    acum(3) = 10
    acum(4) = 30
    InterpretorLogica.SeteazaCampuri C, nC, "PT-Charging_Formular_06.11.2026"
    InterpretorLogica.Interpreteaza E, %(nE)d, Mo, 0, DateSerial(2026, 11, 12), acum, P, nP, cfg, nCfg, rezumat
    Print #fis, "REZ" & Chr(9) & rezumat
    For i = 1 To nP
        linie = "PAS"
        For k = 1 To 20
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
''' % dict(nR=NR, nC=NC, celule='\n'.join(celule), nE=len(EV), ev='\n'.join(evl), out=OUT)

module = ['SablonLogica', 'InterpretorLogica', 'TestFormular']
instaleaza({'SablonLogica': os.path.join(AICI, '..', 'vba', 'SablonLogica.bas'),
            'InterpretorLogica': os.path.join(AICI, '..', 'vba', 'InterpretorLogica.bas')}, {'TestFormular': test})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestFormular.Main', 150)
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
if '--arata' in sys.argv or any(l[0].startswith('EROARE') for l in linii):
    print(out)
# coloane: 1 Nr 2 Activ 3 Bloc 4 Fereastra 5 Titlu 6 Actiune 7 Valoare 8 Creeaza 9 Timeout 10 Obs 11 Sursa 12 Verifica ... 16 Clasa
def gaseste(act, val):
    return [p for p in pasi if p[6] == act and p[7] == val]
def unul(act, val):
    g = gaseste(act, val)
    return g[0] if g else ['?'] * 21
salvari = [p for p in pasi if p[6] == 'TASTE' and p[7].startswith('CTRL+S')]
verificari = [
    ('tranzactia VA01 in bloc VA01', unul('TEXT', '/nVA01')[3] == 'VA01'),
    ('CTRL+/ dinaintea lui /nVF01 e in blocul VF01', any(p[7] == 'CTRL+/' and p[3] == 'VF01' for p in pasi)),
    ('ZLA3 -> {F:Auftragsart}', len(gaseste('TEXT', '{F:Auftragsart}')) == 1),
    ('0060 -> Verkaufsorganisation', any(p[6] == 'TEXT' and p[7].startswith('{F:Verkaufsorganisation|') for p in pasi)),
    ('10 ramane text fix, VERIFICA', unul('TEXT', '10')[12] == 'VERIFICA'),
    ('900001 -> din paranteza clientului', len(gaseste('TEXT', '{F:Auftraggeber (AG)|PARANTEZE}')) == 1),
    ('textul lipit -> Leistungsbeschreibung', len(gaseste('TEXT', '{F:Detaillierte Leistungsbeschreibung}')) == 1),
    ('materialul lipit din Excel -> SNR-Nr. [1]', len(gaseste('TEXT', '{F:SNR-Nr. [1]}')) == 1),
    ('cantitatea 1 -> Menge [1] (nu Pos.), VERIFICA', unul('TEXT', '{F:Menge [1]|0,##}')[12] == 'VERIFICA'),
    ('pretul -> Preis pro ME [1], VERIFICA (si Gesamtbetrag)', unul('TEXT', '{F:Preis pro ME [1]|0,##}')[12] == 'VERIFICA'
        and 'Gesamtbetrag [1]' in unul('TEXT', '{F:Preis pro ME [1]|0,##}')[10]),
    ('data din formular in VF01', len(gaseste('TEXT', '{F:Leistungszeitraum bzw -datum|dd.mm.yyyy}')) == 1),
    ('ZLA3 fara VERIFICA', unul('TEXT', '{F:Auftragsart}')[12] == ''),
    ('fereastra Excel a formularului nu e export', not any(p[6] == 'EXPORT' for p in pasi)),
    ('salvarea in VA01 -> COMANDA', any(p[8] == 'COMANDA' and p[3] == 'VA01' for p in salvari)),
    ('salvarea in VF01 -> FACTURA', any(p[8] == 'FACTURA' and p[3] == 'VF01' for p in salvari)),
    ('ENTER dinaintea salvarii ramane pas separat (fara Creeaza)', any(p[6] == 'TASTE' and p[7] == 'ENTER' and p[8] == '' and p[3] == 'VA01' for p in pasi)),
    ('numarul comenzii tastat in VF01 e dezactivat', unul('TEXT', '12345678')[2] == 'NU' and unul('TEXT', '12345678')[12] == 'VERIFICA'),
    ('pasii obisnuiti nu sunt VERIFICA (fara model)', unul('TASTE', 'TAB')[12] == ''),
    ('asteptare dupa salvare', any(p[6] == 'ASTEAPTA_SCHIMBARE' for p in pasi)),
    ('titlurile fara SID/sesiune', not any('PPT(1)' in p[5] for p in pasi)),
    ('SID PPT', cfg.get('SapTitluContine') == 'PPT'),
]
rau = [n for n, ok in verificari if not ok]
for n, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + n)
print([l[1] for l in linii if l[0] == 'REZ'])
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
