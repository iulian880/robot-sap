"""Testul "Invata diferenta" (v3.10): robotul s-a oprit la un pas, utilizatorul a facut de mana
bucata care lipsea, iar InterpretorLogica (fara model) + PasiDiferenta propun pasii de adaugat
inainte de pas. Ruleaza InterpretorLogica.bas in LibreOffice Basic (VBASupport).
Scenarii (inregistrari simulate, valori anonimizate):
  A. popup nou, inchis cu ENTER          -> un singur pas TASTE_DACA_APARE ENTER pe popup
  B. popup nou, cu un text si ENTER      -> TASTE_DACA_APARE fara taste + pasii de pe popup (fara VERIFICA)
  C. diferenta pe ecranul asteptat       -> pasii raman, toti VERIFICA, fara TASTE_DACA_APARE
  D. doar un click pe popup              -> un pas TASTE_DACA_APARE de completat (VERIFICA: tastele lipsesc)
    python3 tools/test_diferenta.py [--arata]
"""
import os, sys, subprocess, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_diferenta_')
OUT = SCR + '/out.txt'
SID = 'PPT(1)/011 '
OVW = 'Create Debt memo revenue OH: Overview'
HDR = 'Create Debt memo revenue OH: Header Data'


def scenariu(nume):
    ev = []

    def e(t, tip, fer='', clasa='', titlu='', val='', det=''):
        ev.append((t, tip, fer, clasa, titlu, val, det, ''))

    def fer(t, titlu, popup=False):
        e(t, 'FEREASTRA', 'POPUP' if popup else 'SAP', '#32770' if popup else 'SAP_FRONTEND_SESSION', SID + titlu)

    def taste(t, *k):
        for x in k:
            e(t, 'TASTA', val=x)
            t += 0.2

    e(0, 'START', val='Excel 16.0')
    e(0.1, 'EXCEL', 'EXCEL', 'XLMAIN', 'Robot SAP v3.10.xlsm - Excel')
    if nume == 'A':
        fer(2.0, 'Information', popup=True)
        taste(3.0, 'ENTER')
        fer(3.5, OVW)
    elif nume == 'B':
        fer(2.0, 'Please specify an allowed cost center', popup=True)
        e(3.0, 'TEXT', val='12345')
        taste(3.6, 'ENTER')
        fer(4.0, HDR)
    elif nume == 'C':
        fer(2.0, OVW)
        taste(3.0, 'TAB', 'TAB')
        e(4.0, 'TEXT', val='ABC1')
        taste(4.5, 'ENTER')
    elif nume == 'D':
        fer(2.0, 'Information', popup=True)
        e(3.0, 'CLICK', val='120,80')
        fer(3.5, OVW)
    e(6.0, 'STOP', val='tasta Pause')
    return ev


# pasul la care s-a oprit robotul: (fereastra, titlu, bloc)
OPRIRI = {'A': ('SAP', 'OH: Overview', 'VA01'), 'B': ('SAP', 'Header Data', 'VA01'),
          'C': ('SAP', 'OH: Overview', 'VA01'), 'D': ('SAP', 'OH: Overview', 'VA01')}

corp = []
for nume in 'ABCD':
    ev = scenariu(nume)
    corp.append('    Erase E: ReDim E(1 To %d, 1 To 8)' % len(ev))
    for i, x in enumerate(ev, 1):
        for c, y in enumerate(x, 1):
            if c == 1:
                corp.append('    E(%d, 1) = %s' % (i, repr(float(y))))
            elif c == 7 and y != '':
                corp.append('    E(%d, 7) = %s' % (i, repr(float(y))))
            else:
                corp.append('    E(%d, %d) = %s' % (i, c, vb(str(y))))
    f, t, b = OPRIRI[nume]
    corp.append('    InterpretorLogica.SeteazaCampuri Empty, 0, ""')
    corp.append('    InterpretorLogica.Interpreteaza E, %d, Mo, 0, DateSerial(2026, 11, 12), acum, P, nP, cfg, nCfg, rezumat' % len(ev))
    corp.append('    dif = InterpretorLogica.PasiDiferenta(P, nP, %s, %s, %s)' % (vb(f), vb(t), vb(b)))
    corp.append('    Print #fis, "DIF" & Chr(9) & "%s" & Chr(9) & nP & Chr(9) & dif' % nume)
    corp.append('    For i = 1 To nP')
    corp.append('        linie = "PAS" & Chr(9) & "%s"' % nume)
    corp.append('        For k = 1 To 12')
    corp.append('            linie = linie & Chr(9) & Replace(CStr(P(i, k)), Chr(9), " ")')
    corp.append('        Next k')
    corp.append('        Print #fis, linie')
    corp.append('    Next i')

test = r'''Option VBASupport 1
Option Explicit

Private E() As Variant

Sub Main()
    Dim fis As Integer
    Dim Mo(1 To 1, 1 To 10) As Variant
    Dim acum(1 To 4) As Variant
    Dim P As Variant, cfg As Variant, nP As Long, nCfg As Long, rezumat As String, dif As String
    Dim i As Long, k As Long, linie As String

    fis = FreeFile
    Open "%(out)s" For Output As #fis
    On Error GoTo Eroare
    acum(1) = "SAP_FRONTEND_SESSION"
    acum(2) = "#32770"
    acum(3) = 20
    acum(4) = 10
%(corp)s
    Print #fis, "SFARSIT"
    Close #fis
    Exit Sub
Eroare:
    Print #fis, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #fis
End Sub
''' % dict(out=OUT, corp='\n'.join(corp))

module = ['InterpretorLogica', 'TestDiferenta']
instaleaza({'InterpretorLogica': os.path.join(AICI, '..', 'vba', 'InterpretorLogica.bas')}, {'TestDiferenta': test})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestDiferenta.Main', 150)
curata(module)
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-2000:], r.stderr[-2000:])
    sys.exit(1)
brut = open(OUT, 'rb').read()
try:
    out = brut.decode('utf-8')
except UnicodeDecodeError:
    out = brut.decode('latin-1')
if '--arata' in sys.argv:
    print(out)
linii = [l.split('\t') for l in out.splitlines()]
dif = {l[1]: (int(l[2]), l[3]) for l in linii if l[0] == 'DIF'}
pasi = {}
for l in linii:
    if l[0] == 'PAS':
        pasi.setdefault(l[1], []).append(l[2:])
# coloane: 0 Nr, 1 Activ, 2 Bloc, 3 Fereastra, 4 Titlu, 5 Actiune, 6 Valoare, 7 Creeaza, 8 Timeout, 9 Obs, 10 Sursa, 11 Verifica
A, B, C = pasi.get('A', []), pasi.get('B', []), pasi.get('C', [])
activi = lambda L: [p for p in L if p[1].upper() != 'NU']
verificari = [
    ('a rulat pana la capat', 'SFARSIT' in out and not any(l[0].startswith('EROARE') for l in linii)),
    ('A: popup nou inchis cu ENTER -> TASTE_DACA_APARE ENTER pe popup',
     len(activi(A)) >= 1 and activi(A)[0][5] == 'TASTE_DACA_APARE' and activi(A)[0][3] == 'POPUP'
     and 'Information' in activi(A)[0][4] and activi(A)[0][6].strip() == 'ENTER'),
    ('A: pasul de pe popup nu e VERIFICA', len(activi(A)) >= 1 and activi(A)[0][11] != 'VERIFICA'),
    ('A: numerotati 1.. si in blocul pasului (VA01)', all(p[2] == 'VA01' for p in A) and [p[0] for p in A] == [str(i) for i in range(1, len(A) + 1)]),
    ('A: rezumat spune fereastra noua', 'Fereastra noua' in dif.get('A', (0, ''))[1]),
    ('B: primul pas = TASTE_DACA_APARE fara taste pe popup',
     len(activi(B)) >= 3 and activi(B)[0][5] == 'TASTE_DACA_APARE' and activi(B)[0][6] == '' and activi(B)[0][3] == 'POPUP'),
    ('B: textul si ENTER-ul de pe popup urmeaza, pe acelasi popup, fara VERIFICA',
     len(activi(B)) >= 3 and activi(B)[1][5] == 'TEXT' and activi(B)[1][3] == 'POPUP' and activi(B)[1][4] == activi(B)[0][4]
     and activi(B)[2][5] == 'TASTE' and 'ENTER' in activi(B)[2][6] and activi(B)[1][11] != 'VERIFICA' and activi(B)[2][11] != 'VERIFICA'),
    ('C: pe ecranul asteptat -> fara TASTE_DACA_APARE, toti VERIFICA',
     len(activi(C)) >= 1 and all(p[5] != 'TASTE_DACA_APARE' for p in C) and all(p[11] == 'VERIFICA' for p in activi(C))),
    ('C: rezumat spune ca nu e fereastra noua', 'Nu e o fereastra noua' in dif.get('C', (0, ''))[1]),
    ('D: doar click pe popup -> pas TASTE_DACA_APARE de completat (VERIFICA, nota despre click)',
     len(activi(pasi.get('D', []))) == 1 and activi(pasi['D'])[0][5] == 'TASTE_DACA_APARE'
     and activi(pasi['D'])[0][11] == 'VERIFICA' and 'click' in activi(pasi['D'])[0][9]),
]
rau = [n for n, ok in verificari if not ok]
for n, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + n)
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
