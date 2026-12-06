"""Binder Spares (v3.47) in LibreOffice Basic: scriptul livrat in registru (BinderScript) si regulile pure (BinderLogica)."""
import os, sys, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(tempfile.gettempdir(), 'robot_sap_test_binder.txt')
OUT_SCRIPT = os.path.join(tempfile.gettempdir(), 'robot_sap_test_binder_script.py')

CAZURI = [  # (nume, expresie Basic, asteptat)
    ('MarkUp: produse 17-103, Totals 171 -> 104..170', 'BinderLogica.RanduriGoaleMarkUp(MU, 175)', ','.join(str(r) for r in range(104, 171))),
    ('MarkUp fara Totals -> nimic', 'BinderLogica.RanduriGoaleMarkUp(MU2, 175)', ''),
    ('Quote: produse 14-100, zerouri 101-167, gol pana la 302 -> 101..302', 'BinderLogica.RanduriGoaleQuote(QU, 302)', ','.join(str(r) for r in range(101, 303))),
    ('Quote cu un text dupa produse: randul lui ramane', 'BinderLogica.RanduriGoaleQuote(QU2, 110)', ','.join(str(r) for r in range(101, 111) if r != 105)),
    ('NumeDosar: caractere interzise -> _', 'BinderLogica.NumeDosar("AFC0000001", "INB Spares 1/2: 10")', 'AFC0000001 INB Spares 1_2_ 10'),
    ('NumeDosar: spatii duble stranse, fara punct la sfarsit', 'BinderLogica.NumeDosar("AFC0000001", "  Titlu   cu  spatii. ")', 'AFC0000001 Titlu cu spatii'),
    ('NumeDosar: cel mult 120 de caractere', 'CStr(Len(BinderLogica.NumeDosar("AFC0000001", String(200, "x"))))', '120'),
    ('NumeDosar: titlu gol -> doar numarul', 'BinderLogica.NumeDosar("AFC0000001", "")', 'AFC0000001'),
    # v3.73: JackR_EP1, foaia Invoice / Credit completata (C8, C11-16, C19, C25-27, C30-35, C44)
    ('JackR: foaia Invoice completata', 'CStr(BinderLogica.FoaieJackRCompletata(JI))', 'True'),
    ('JackR: foaia Credit goala (doar etichete si textul de exemplu la Amount)', 'CStr(BinderLogica.FoaieJackRCompletata(JC))', 'False'),
    ('JackR: doar textul (C31) completat', 'CStr(BinderLogica.FoaieJackRCompletata(JT))', 'True'),
    ('JackR: Net = 0 nu inseamna completata', 'CStr(BinderLogica.FoaieJackRCompletata(JZ))', 'False'),
    # v3.92: instalarea automata de la PORNESTE (randul din Log)
    ('Dependinte: OK = gata', 'CStr(BinderLogica.DependinteGata("OK" & Chr(9)))', 'True'),
    ('Dependinte: LIPSA nu e gata', 'CStr(BinderLogica.DependinteGata("LIPSA" & Chr(9) & "Tesseract" & Chr(9)))', 'False'),
    ('Dependinte: totul era instalat', 'BinderLogica.MesajDependinte("OK" & Chr(9), "")',
     'INSTALARE AUTOMATA: pypdf, Pillow, extract-msg si Tesseract OCR sunt deja instalate'),
    ('Dependinte: instalate acum', 'BinderLogica.MesajDependinte("OK" & Chr(9) & "Pillow, Tesseract", "")',
     'INSTALARE AUTOMATA: am instalat Pillow, Tesseract; pypdf, Pillow, extract-msg si Tesseract OCR sunt gata'),
    ('Dependinte: lipsa cu motiv', 'BinderLogica.MesajDependinte("LIPSA" & Chr(9) & "Tesseract" & Chr(9) & "Tesseract: cod 2", "")',
     'INSTALARE AUTOMATA: lipsesc Tesseract (Tesseract: cod 2). Nu vor merge: formularele scanate JosefE_EP1 (OCR). Rularea merge mai departe. Instaleaza manual (GHID, Instalare automata) sau redeschide registrul ca sa reincerce.'),
    ('Dependinte: Python nu porneste = nu merge nimic din Python', 'BinderLogica.MesajDependinte("", "Python (py) nu porneste")',
     'INSTALARE AUTOMATA: Python (py) nu porneste. Nu vor merge: binder-ul si PDF-ul facturii EP1, formularele scanate JosefE_EP1 (OCR), aprobarea RBGA din email in binder. Rularea merge mai departe. Instaleaza manual (GHID, Instalare automata) sau redeschide registrul ca sa reincerce.'),
    ('Dependinte: ce nu merge fara pypdf si extract-msg', 'BinderLogica.EfectDependinte("pypdf, extract-msg")', 'binder-ul si PDF-ul facturii EP1, formularele scanate JosefE_EP1 (OCR), aprobarea RBGA din email in binder'),
    ('Dependinte: doar extract-msg', 'BinderLogica.EfectDependinte("extract-msg")', 'aprobarea RBGA din email in binder'),
    ('Dependinte: problema pentru mesajul OCR', 'BinderLogica.ProblemaDependinte("EROARE" & Chr(9) & "x", "")', 'verificarea nu a mers: x'),
    ('Dependinte: scriptul nu a raspuns', 'BinderLogica.ProblemaDependinte("", "")', 'scriptul Python nu a raspuns'),
    ('Dependinte: gata = fara problema', 'BinderLogica.ProblemaDependinte("OK" & Chr(9) & "Pillow", "")', ''),
    ('Dependinte: dependinte.ok scris de Python = nu se mai verifica',
     'CStr(BinderLogica.DependinteMarcate("OK" & Chr(9) & BinderLogica.DEP_MARCAJ & Chr(9) & "2026-12-01 10:00:00" & Chr(10)))', 'True'),
    ('Dependinte: fara dependinte.ok = se verifica', 'CStr(BinderLogica.DependinteMarcate(""))', 'False'),
    ('Dependinte: alta lista de pachete = se verifica din nou',
     'CStr(BinderLogica.DependinteMarcate("OK" & Chr(9) & "pypdf, Pillow" & Chr(9) & "2026-12-01"))', 'False'),
]
umple = ['    Dim r As Long',
         '    ReDim MU(1 To 175, 1 To 25): ReDim MU2(1 To 175, 1 To 25): ReDim QU(1 To 302, 1 To 14): ReDim QU2(1 To 110, 1 To 14)',
         '    MU(3, 9) = "Eticheta"',
         '    For r = 17 To 103: MU(r, 9) = "Produs " & r: MU(r, 13) = "EUR": MU(r, 14) = 10: MU2(r, 9) = "Produs": Next r',
         '    For r = 104 To 170: MU(r, 13) = "EUR": MU(r, 14) = 0: MU(r, 22) = "#DIV/0!": Next r',
         '    MU(171, 8) = "Totals": MU(171, 14) = 870',
         '    For r = 14 To 100: QU(r, 2) = "Produs " & r: QU(r, 5) = 10: QU(r, 6) = "GBP": QU2(r, 2) = "Produs": Next r',
         '    For r = 101 To 167: QU(r, 2) = 0: QU(r, 3) = 0: QU(r, 5) = 0: QU(r, 6) = "GBP": Next r',
         '    For r = 101 To 110: QU2(r, 2) = 0: QU2(r, 6) = "GBP": Next r',
         '    QU2(105, 3) = "Nota de livrare"',
         '    ReDim JI(1 To 60, 1 To 3): ReDim JC(1 To 60, 1 To 3): ReDim JT(1 To 60, 1 To 3): ReDim JZ(1 To 60, 1 To 3)',
         '    For r = 1 To 49: JC(r, 2) = "Eticheta " & r: JI(r, 2) = "Eticheta " & r: Next r',
         '    JC(24, 3) = ChrW(163) & " or " & ChrW(8364): JI(24, 3) = ChrW(163)',
         '    JI(8, 3) = 36000001: JI(19, 3) = "FAO Jane Doe / Purchase Order: 97500": JI(25, 3) = 100: JI(27, 3) = 120',
         '    JT(31, 3) = "Second line"',
         '    JZ(25, 3) = 0: JZ(26, 3) = 0: JZ(27, 3) = 0']
cod = ['Option VBASupport 1', 'Option Explicit', 'Private MU() As Variant, MU2() As Variant, QU() As Variant, QU2() As Variant', 'Private JI() As Variant, JC() As Variant, JT() As Variant, JZ() As Variant', '',
       'Sub Main()', '    Dim f As Integer'] + umple + [
       '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT_SCRIPT), '    Print #f, BinderScript.Text();', '    Close #f',
       '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT), '    On Error Resume Next']
for nume, expr, _ in CAZURI:
    cod += ['    Err.Clear', '    Print #f, %s & Chr(9) & %s' % (vb(nume), expr),
            '    If Err.Number <> 0 Then Print #f, %s & Chr(9) & "EROARE " & Err.Description' % vb(nume)]
cod += ['    Close #f', 'End Sub']
instaleaza({'BinderScript': os.path.join(AICI, '..', 'vba', 'BinderScript.bas'),
            'BinderLogica': os.path.join(AICI, '..', 'vba', 'BinderLogica.bas'),
            'Ep1Logica': os.path.join(AICI, '..', 'vba', 'Ep1Logica.bas')}, {'TestBinder': '\n'.join(cod)})
for o in (OUT, OUT_SCRIPT):
    if os.path.exists(o):
        os.remove(o)
r = ruleaza('Standard.TestBinder.Main', 150)
curata(['BinderScript', 'BinderLogica', 'Ep1Logica', 'TestBinder'])

rau = []
def verifica(nume, ok, detalii=''):
    print(('OK    ' if ok else 'ESUAT ') + nume + ('' if ok else ' -> ' + str(detalii)[:300]))
    if not ok:
        rau.append(nume)

original = open(os.path.join(AICI, 'binder_spares.py'), encoding='utf-8').read().replace('\r\n', '\n')
livrat = open(OUT_SCRIPT, encoding='utf-8', newline='').read() if os.path.exists(OUT_SCRIPT) else None
verifica('BinderScript.Text() = tools/binder_spares.py, byte cu byte', livrat == original,
         'nu a rulat' if livrat is None else 'difera de la caracterul %d' % next((i for i, (a, b) in enumerate(zip(livrat, original)) if a != b), min(len(livrat), len(original))))

rez = {}
if os.path.exists(OUT):
    for l in open(OUT, encoding='latin-1').read().splitlines():
        k, _, v = l.partition('\t')
        rez[k] = v
for nume, _, ast in CAZURI:
    verifica(nume, rez.get(nume) == ast, rez.get(nume, 'nu a rulat'))

print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
