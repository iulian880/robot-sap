"""Testul pentru ruleaza(): la depasirea timpului se opresc si procesele pornite de soffice (pe Linux soffice e un
script care porneste soffice.bin ca proces copil). Nu foloseste LibreOffice: SOFFICE indica un script fals.
    python3 tools/test_ruleaza.py
"""
import os, sys, tempfile, time
SCR = tempfile.mkdtemp(prefix='test_ruleaza_')
os.environ['LO_PROFILE'] = os.path.join(SCR, 'profil')
os.makedirs(os.path.join(SCR, 'profil', 'user', 'basic', 'Standard'))
open(os.path.join(SCR, 'profil', 'user', 'basic', 'Standard', 'script.xlb'), 'w').write(
    '<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard">\n</library:library>\n')
PID = os.path.join(SCR, 'copil.pid')
fals = os.path.join(SCR, 'soffice')
open(fals, 'w').write('#!/bin/sh\nsleep 300 &\necho $! > "%s"\nwait\n' % PID)
os.chmod(fals, 0o755)
os.environ['SOFFICE'] = fals
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from test_interpretor_util import ruleaza

r = ruleaza('Standard.Nimic.Main', 2)
time.sleep(0.5)
copil = int(open(PID).read())
try:
    os.kill(copil, 0)
    viu = True
except OSError:
    viu = False
# In containere (cloud) PID 1 nu culege procesele orfane: procesul oprit ramane zombie (Z), deci nu mai ruleaza.
if viu and os.path.exists('/proc/%d/stat' % copil):
    viu = open('/proc/%d/stat' % copil).read().rsplit(')', 1)[-1].split()[0] != 'Z'
verificari = [('timeout -> 124', r.returncode == 124), ('procesul copil al lui soffice e oprit', not viu)]
rau = 0
for nume, ok in verificari:
    print(('OK   ' if ok else 'RAU  ') + ' ' + nume)
    rau += not ok
if viu:
    os.kill(copil, 9)
print('TOATE TESTELE AU TRECUT' if not rau else '%d PROBLEME' % rau)
sys.exit(1 if rau else 0)
