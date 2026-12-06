"""Testul pentru "Pasi la 5 s": un pas care incepe cu URMATORUL continua textul de dinainte
(InterpretorLogica.PasLipitDeAnterior) si nu se desparte de el prin pauza si readucerea SAP in fata,
altfel lista de istoric a SAP se inchide si URMATORUL nu mai stie ca SAP nu a sarit in campul urmator.
    python3 tools/test_pas_cu_pas.py
"""
import os, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_pas_cu_pas_')
OUT = os.path.join(SCR, 'out.txt')

CAZURI = [  # (actiune, valoare, lipit?)
    ('TASTE', 'URMATORUL CTRL+A', True),
    ('TASTE', 'urmatorul', True),
    ('TASTE', '  URMATORUL*2 CTRL+A', True),
    ('TASTE', 'TAB URMATORUL', False),
    ('TASTE', 'CTRL+A', False),
    ('TASTE', 'ENTER', False),
    ('TEXT', 'URMATORUL', False),
    ('TASTE_DACA_APARE', 'URMATORUL', False),
    ('TASTE', '', False),
]

linii = ['Sub Main', '    Dim f As Integer', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT)]
for act, val, _ in CAZURI:
    linii.append('    Print #f, CStr(InterpretorLogica.PasLipitDeAnterior(%s, %s))' % (vb(act), vb(val)))
linii += ['    Close #f', 'End Sub']

instaleaza({'InterpretorLogica': os.path.join(AICI, '..', 'vba', 'InterpretorLogica.bas')},
           {'TestPasCuPas': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestPasCuPas.Main')
finally:
    curata(['InterpretorLogica', 'TestPasCuPas'])

if not os.path.exists(OUT):
    print('NU A RULAT', r.stdout[-1500:], r.stderr[-1500:])
    sys.exit(1)
rez = [l.strip() for l in open(OUT, encoding='utf-8', errors='replace').read().splitlines()]
rau = 0
for (act, val, asteptat), got in zip(CAZURI, rez + [''] * len(CAZURI)):
    ok = got.lower() == str(asteptat).lower()
    print(('OK    ' if ok else 'ESUAT ') + '%s %r -> lipit de pasul anterior: %s%s' % (act, val, got, '' if ok else ' (asteptat %s)' % asteptat))
    rau += not ok
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % rau)
sys.exit(1 if rau else 0)
