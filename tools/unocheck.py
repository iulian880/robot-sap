"""Verificarea compilarii: deschide workbook-ul in LibreOffice (ascuns) si apeleaza macro-urile date.

    python3 unocheck.py "../livrabile/Robot SAP v3.xlsm" "Tema.Sym(65)" Flux.InRulare ...

Fiecare tinta e Modul.Functie, optional cu argumente literale Python intre paranteze. Rezultat pe linie:
OK, SYNTAX? (eroare de compilare/sintaxa), ARGUMENTE (tinta cere alte argumente: modulul nu s-a compilat,
verificarea nu a avut loc), LO-LIPSA (constanta Excel necunoscuta in LibreOffice) sau runtime (cod care cere Excel).
Constantele din lo_constante_lipsa.txt se declara intr-un modul al profilului separat, ca modulele sa se compileze complet. Iesire 1 daca apare SYNTAX? sau ARGUMENTE, sau daca nu a rulat.
Ruleaza ca macro Basic prin soffice, in profilul LibreOffice separat din test_interpretor_util
(fara Python UNO; pe macOS Python-ul din LibreOffice nu poate fi pornit din terminal). Workbook-ul se
deschide cu MacroExecutionMode 4 doar pentru aceasta incarcare; setarile de securitate nu se schimba."""
import ast, os, sys, tempfile
from test_interpretor_util import vb, ruleaza

if len(sys.argv) < 3:
    raise SystemExit(__doc__)
cale = os.path.abspath(sys.argv[1])
tinte = sys.argv[2:]
out = os.path.join(tempfile.mkdtemp(prefix='unocheck_'), 'out.txt')


def literal_basic(v):
    if isinstance(v, bool):
        return 'True' if v else 'False'
    if isinstance(v, (int, float)):
        return repr(v)
    return vb(v)


CONSTANTE = {}
for l in open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'lo_constante_lipsa.txt'), encoding='utf-8'):
    l = l.split('#', 1)[0].strip()
    if '=' in l:
        nume, valoare = (x.strip() for x in l.split('=', 1))
        CONSTANTE[nume] = int(valoare)
LIPSA = set(CONSTANTE)
SHIM = 'Option VBASupport 1\n' + ''.join('Public Const %s As Long = %d\n' % kv for kv in CONSTANTE.items())

apeluri = []
for t in tinte:
    args = ()
    if '(' in t:
        t, a = t.split('(', 1)
        args = ast.literal_eval('(' + a.rstrip(')') + ',)')
    apeluri.append('    Incearca oSP, f, %s, Array(%s)' % (vb(t), ', '.join(literal_basic(x) for x in args)))
# Primul apel care incarca biblioteca VBAProject prin script provider pica uneori cu o eroare aleatorie ("Internal
# error", "Return without Gosub"...), oricare ar fi tinta; al doilea apel la aceeasi tinta trece (LibreOffice 26.8.3,
# verificat 19.11.2026, si pe codul neschimbat). De aceea fiecare tinta are inainte un apel de incalzire, cu rezultatul
# ignorat; o eroare reala de compilare pica si la apelul verificat.
apeluri = [linie for a in apeluri for linie in (a.replace('Incearca oSP, f,', 'Incalzeste oSP,', 1), a)]

cod = '''Sub Verifica
    Dim f As Integer, oDoc As Object, oSP As Object
    Dim p(1) As New com.sun.star.beans.PropertyValue
    f = FreeFile
    Open %(out)s For Output As #f
    p(0).Name = "Hidden" : p(0).Value = True
    p(1).Name = "MacroExecutionMode" : p(1).Value = 4
    oDoc = StarDesktop.loadComponentFromURL(ConvertToURL(%(cale)s), "_blank", 0, p())
    oSP = oDoc.getScriptProvider()
%(apeluri)s
    oDoc.close(True)
    Print #f, "SFARSIT"
    Close #f
End Sub

Sub Incalzeste(oSP As Object, t As String, args As Variant)
    Dim oScr As Object, aIdx(), aOut(), r As Variant
    On Error Resume Next
    oScr = oSP.getScript("vnd.sun.star.script:VBAProject." & t & "?language=Basic&location=document")
    r = oScr.invoke(args, aIdx(), aOut())
End Sub

Sub Incearca(oSP As Object, f As Integer, t As String, args As Variant)
    Dim oScr As Object, aIdx(), aOut(), r As Variant
    On Error GoTo Eroare
    oScr = oSP.getScript("vnd.sun.star.script:VBAProject." & t & "?language=Basic&location=document")
    r = oScr.invoke(args, aIdx(), aOut())
    Print #f, "OK" & Chr(9) & t
    Exit Sub
Eroare:
    Print #f, "EROARE" & Chr(9) & t & Chr(9) & Replace(Replace(Error$, Chr(13), ""), Chr(10), " | ")
End Sub
''' % dict(out=vb(out), cale=vb(cale), apeluri='\n'.join(apeluri))

from test_interpretor_util import instaleaza, curata
instaleaza({}, {'UcCompilare': cod, 'UcConstanteExcel': SHIM})
try:
    r = ruleaza('Standard.UcCompilare.Verifica', 180)
finally:
    curata(['UcCompilare', 'UcConstanteExcel'])
if not os.path.exists(out) or 'SFARSIT' not in open(out, encoding='latin-1').read():
    print('NU A RULAT. exit', r.returncode, (r.stdout or '')[-1500:], (r.stderr or '')[-1500:])
    sys.exit(1)


def tip_eroare(mesaj):
    """SYNTAX? = eroare de compilare; LO-LIPSA = constanta Excel necunoscuta in LibreOffice; runtime = altceva."""
    if 'wrong number of parameters' in mesaj.lower():
        return 'ARGUMENTE'  # LibreOffice refuza apelul inainte sa compileze modulul: verificarea nu a avut loc
    if 'variable not defined' in mesaj.lower():
        nume = mesaj.split('Additional information:')[-1].strip(' |') if 'Additional information:' in mesaj else ''
        return 'LO-LIPSA' if nume in LIPSA else 'SYNTAX? '
    # Prin macro Basic, o eroare de sintaxa in modulul apelat ajunge ca "Internal error" (verificat cu LibreOffice 26.8.3).
    if 'syntax' in mesaj.lower() or 'compil' in mesaj.lower() or 'internal error' in mesaj.lower():
        return 'SYNTAX? '
    return 'runtime '


sintaxa = False
for linie in open(out, encoding='latin-1').read().splitlines():
    parti = linie.split('\t')
    if parti[0] == 'OK':
        print('OK      ', parti[1])
    elif parti[0] == 'EROARE':
        mesaj = parti[2] if len(parti) > 2 else ''
        tip = tip_eroare(mesaj)
        sintaxa = sintaxa or tip in ('SYNTAX? ', 'ARGUMENTE')
        print(tip, parti[1], '->', mesaj[:400])
sys.exit(1 if sintaxa else 0)
