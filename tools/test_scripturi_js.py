"""Testele scripturilor JavaScript din VBA (BrowserLogica.bas, v3.40).
LibreOffice ruleaza fiecare functie Script* (gasite singure in modul, deci si cele noi) si scrie textul
intors intr-un fisier .js; tools/js/test_scripturi.js (Node + jsdom) verifica sintaxa, raspunsurile la un
fetch simulat si Propose Solution pe o pagina ServiceNow simulata. Date anonimizate, fara retea.
    python3 tools/test_scripturi_js.py        (o data: cd tools/js && npm ci)
"""
import os, re, shutil, subprocess, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
MODUL = os.environ.get('TEST_MODUL') or os.path.join(AICI, '..', 'vba', 'BrowserLogica.bas')   # TEST_MODUL: o copie stricata intentionat
SCR = tempfile.mkdtemp(prefix='test_scripturi_js_')

# valoarea de test a fiecarui parametru (dupa nume); un parametru nou fara valoare opreste testul
VALORI = {
    'tabel': '"x_demo_case"',
    'sysid': '"0123456789abcdef0123456789abcdef"',
    'sysidatasament': '"0123456789abcdef0123456789abcdef"',
    'numar': '"AFC0003822"',
    'offset': '200',
    'facturi': '"300529457" & Chr(13) & Chr(10) & "300529458"',
    'corpjson': '"{" & Chr(34) & "state" & Chr(34) & ":" & Chr(34) & "6" & Chr(34) & "}"',
    'numefisier': '"1800000001_AFC0000001.pdf"',
    'base64': '"JVBERi0xLjQK"',
    'comentariu': '"Amount not approved yet. Waiting for approval"',
    'approver': '"TST1ABC"',
    'camp': '"invoice_numbers"',
    # v3.80 (Sentry): id-ul unei liste din Workspace si un filtru cu ' si " (trebuie sa ajunga intact in sysparm_query)
    'listid': '"' + '3' * 32 + '"',
    'filtru': '"stateIN1,10,18^short_descriptionLIKEa\'b" & Chr(34) & "c"',
}

def esec(mesaj):
    print('ESUAT ' + mesaj)
    print('1 TESTE AU ESUAT')
    sys.exit(1)

if not shutil.which('node'):
    esec('node lipseste (pe Mac: brew install node)')
if not os.path.isdir(os.path.join(AICI, 'js', 'node_modules', 'jsdom')):
    esec('jsdom lipseste: ruleaza o data  cd tools/js && npm ci')

text = open(MODUL, encoding='utf-8', errors='replace').read().replace(' _\n', ' ')
functii = re.findall(r'^Public Function (Script\w+)\(([^)]*)\)', text, re.M)
if not functii:
    esec('nu am gasit nicio functie Script* in BrowserLogica.bas')

apeluri = []                                   # (fisier, expresie Basic)
for nume, parametri in functii:
    args, optional = [], False
    for p in [x.strip() for x in parametri.split(',') if x.strip()]:
        m = re.match(r'(Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)', p)
        if m.group(1):
            optional = True                    # parametrii optionali raman la valoarea implicita
            continue
        cheie = m.group(2).lower()
        if cheie not in VALORI:
            esec('%s: adauga in VALORI o valoare de test pentru parametrul %s' % (nume, m.group(2)))
        args.append(VALORI[cheie])
    apeluri.append((nume + '.js', 'BrowserLogica.%s(%s)' % (nume, ', '.join(args))))
    # varianta cu parametrul optional True (v3.75: ScriptDiagAprobarePagina deschide fereastra Initiate Approval)
    sufixe = {'ScriptProposeSolution': '_proba', 'ScriptTichetDupaNumarComplet': '_open', 'ScriptDiagAprobarePagina': '_fereastra'}
    if nume in sufixe and optional:
        sufix = sufixe[nume]
        apeluri.append((nume + sufix + '.js', 'BrowserLogica.%s(%s, True)' % (nume, ', '.join(args))))

linii = ['Sub Main', '    Dim f As Integer']
for fisier, expr in apeluri:
    linii += ['    f = FreeFile', '    Open %s For Output As #f' % vb(os.path.join(SCR, fisier)),
              '    Print #f, %s' % expr, '    Close #f']
linii.append('End Sub')

instaleaza({'BrowserLogica': MODUL}, {'TestScripturiJs': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestScripturiJs.Main')
finally:
    curata(['BrowserLogica', 'TestScripturiJs'])

lipsa = [f for f, _ in apeluri if not os.path.exists(os.path.join(SCR, f))]
if lipsa:
    print('NU A RULAT (modulul lipseste sau nu compileaza): lipsesc', lipsa, r.stdout[-400:], r.stderr[-400:])
    print('1 TESTE AU ESUAT')
    sys.exit(1)

n = subprocess.run(['node', os.path.join(AICI, 'js', 'test_scripturi.js'), SCR], capture_output=True, text=True, timeout=120)
print(n.stdout, end='')
if n.stderr.strip():
    print(n.stderr[-1500:])
sys.exit(n.returncode)
