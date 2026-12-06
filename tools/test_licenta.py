"""Testul miezului de licenta (Licenta.bas, partile pure): ruleaza in LibreOffice Basic
aritmetica pe 32 de biti (portabila), PRF-ul, codul de calculator si generarea/verificarea
cheii de activare. Partea Windows (amprenta reala) nu se poate testa aici.
    python3 tools/test_licenta.py [--arata]
"""
import os, sys, subprocess, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_licenta_')
OUT = SCR + '/out.txt'

test = r'''Option VBASupport 1
Option Explicit

Sub Main()
    Dim fis As Integer
    Dim i As Long, cod As String, cheie As String, s As String
    Dim secret As String, c1 As String, c2 As String

    fis = FreeFile
    Open "%(out)s" For Output As #fis
    On Error GoTo Eroare

    ' determinism PRF
    Print #fis, "PRF1" & Chr(9) & LicentaLogica.Prf("secret", "mesaj")
    Print #fis, "PRF2" & Chr(9) & LicentaLogica.Prf("secret", "mesaj")
    Print #fis, "PRF_ALT_MSG" & Chr(9) & LicentaLogica.Prf("secret", "mesak")
    Print #fis, "PRF_ALT_KEY" & Chr(9) & LicentaLogica.Prf("secretX", "mesaj")
    Print #fis, "PRF_GOL" & Chr(9) & LicentaLogica.Prf("", "")
    Print #fis, "PRF_LUNG" & Chr(9) & LicentaLogica.Prf("cheie foarte lunga de secret pentru test 123", "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 mesaj lung")

    ' cod calculator: determinist si sensibil
    Print #fis, "COD1" & Chr(9) & LicentaLogica.CodCalculatorDin("1234567890", "PC-TEST", "{abcd-1234}")
    Print #fis, "COD2" & Chr(9) & LicentaLogica.CodCalculatorDin("1234567890", "PC-TEST", "{abcd-1234}")
    Print #fis, "COD_ALT" & Chr(9) & LicentaLogica.CodCalculatorDin("1234567890", "PC-ALTUL", "{abcd-1234}")
    Print #fis, "COD_FARA_GUID" & Chr(9) & LicentaLogica.CodCalculatorDin("1234567890", "PC-TEST", "")

    ' normalizare (cratime/spatii/mici dispar)
    Print #fis, "NORM" & Chr(9) & LicentaLogica.Normalizeaza("abcd-ef23  xy-77")

    ' round-trip generare/verificare, multe coduri
    secret = "SECRETDETEST1234567890ABCDEFGHJKLMNP"
    Dim bun As Long, reusit As Long
    bun = 0 : reusit = 0
    For i = 1 To 200
        cod = LicentaLogica.CodCalculatorDin(CStr(i * 2654435761#), "PC" & CStr(i), "{guid-" & CStr(i) & "}")
        cheie = LicentaLogica.CheiePentru(secret, cod)
        reusit = reusit + 1
        ' cheia corecta verifica
        If LicentaLogica.VerificaPereche(secret, cod, cheie) Then bun = bun + 1
        ' cheia cu cratime scoase verifica la fel
        If Not LicentaLogica.VerificaPereche(secret, cod, LicentaLogica.Normalizeaza(cheie)) Then bun = bun - 1000
        ' cheia altui cod NU verifica
        c2 = LicentaLogica.CodCalculatorDin(CStr(i), "PCX" & CStr(i), "{g2-" & CStr(i) & "}")
        If LicentaLogica.VerificaPereche(secret, cod, LicentaLogica.CheiePentru(secret, c2)) Then bun = bun - 1000
        ' alt secret NU verifica
        If LicentaLogica.VerificaPereche("ALTSECRET9999", cod, cheie) Then bun = bun - 1000
    Next i
    Print #fis, "ROUNDTRIP" & Chr(9) & bun & Chr(9) & reusit

    ' format cheie: 4 grupe de 4, doar Base32
    cheie = LicentaLogica.CheiePentru(secret, LicentaLogica.CodCalculatorDin("9","A","B"))
    Print #fis, "FORMAT" & Chr(9) & cheie & Chr(9) & Len(cheie)

    ' coliziuni: 400 de coduri distincte -> chei distincte (fara Dictionary)
    Dim toate As String, coliziuni As Long
    toate = "|" : coliziuni = 0
    For i = 1 To 400
        cheie = LicentaLogica.Normalizeaza(LicentaLogica.CheiePentru(secret, LicentaLogica.CodCalculatorDin(CStr(i), "P" & CStr(i), CStr(i))))
        If InStr(toate, "|" & cheie & "|") > 0 Then coliziuni = coliziuni + 1
        toate = toate & cheie & "|"
    Next i
    Print #fis, "COLIZIUNI" & Chr(9) & coliziuni

    Print #fis, "SFARSIT"
    Close #fis
    Exit Sub
Eroare:
    Print #fis, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #fis
End Sub
''' % dict(out=OUT)

module = ['LicentaLogica', 'TestLicenta']
instaleaza({'LicentaLogica': os.path.join(AICI, '..', 'vba', 'LicentaLogica.bas')}, {'TestLicenta': test})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestLicenta.Main', 150)
curata(module)
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-3000:], r.stderr[-1500:])
    sys.exit(1)
out = open(OUT, encoding='latin-1').read()
if '--arata' in sys.argv or 'EROARE' in out:
    print(out)
d = {l.split('\t')[0]: l.split('\t')[1:] for l in out.splitlines() if '\t' in l}
ver = [
    ('PRF determinist', d.get('PRF1') == d.get('PRF2')),
    ('PRF sensibil la mesaj', d.get('PRF1') != d.get('PRF_ALT_MSG')),
    ('PRF sensibil la cheie', d.get('PRF1') != d.get('PRF_ALT_KEY')),
    ('PRF da 16 caractere', len((d.get('PRF1') or [''])[0]) == 16),
    ('PRF merge pe gol si lung', bool(d.get('PRF_GOL')) and bool(d.get('PRF_LUNG'))),
    ('cod calculator determinist', d.get('COD1') == d.get('COD2')),
    ('cod sensibil la nume PC', d.get('COD1') != d.get('COD_ALT')),
    ('cod merge fara GUID', bool(d.get('COD_FARA_GUID'))),
    ('normalizare', d.get('NORM') == ['ABCDEF23XY77']),
    ('round-trip chei (200)', d.get('ROUNDTRIP') == ['200', '200']),
    ('format cheie 4x4 = 19 car', d.get('FORMAT') and d['FORMAT'][1] == '19' and d['FORMAT'][0].count('-') == 3),
    ('fara coliziuni (500 coduri)', d.get('COLIZIUNI') == ['0']),
]
rau = [n for n, ok in ver if not ok]
for n, ok in ver:
    print(('OK    ' if ok else 'ESUAT ') + n)
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
