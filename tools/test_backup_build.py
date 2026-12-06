"""Testul pentru backup_build.sh: face backup-ul iesirii build-ului si pastreaza doar ultimele 10 astfel de backup-uri.
Alte fisiere din backups/ nu se ating. Nu foloseste LibreOffice.
    python3 tools/test_backup_build.py
"""
import os, subprocess, sys, tempfile
AICI = os.path.dirname(os.path.abspath(__file__))
R = tempfile.mkdtemp(prefix='test_backup_')
os.makedirs(os.path.join(R, 'livrabile'))
os.makedirs(os.path.join(R, 'backups'))
open(os.path.join(R, 'livrabile', 'Robot SAP v3.xlsm'), 'w').write('nou')
vechi = ['Robot SAP v3.20261101-0900%02d.xlsm' % i for i in range(12)]
for n in vechi:
    open(os.path.join(R, 'backups', n), 'w').write('vechi')
altele = ['Robot SAP v3.10.root-copy.xlsm', 'GHID.20261116-004700.root-copy.md', 'Altceva.20261101-090000.xlsm']
for n in altele:
    open(os.path.join(R, 'backups', n), 'w').write('x')
r = subprocess.run(['bash', os.path.join(AICI, 'backup_build.sh'), R], capture_output=True, text=True)
ramase = sorted(os.listdir(os.path.join(R, 'backups')))
build = [n for n in ramase if n.startswith('Robot SAP v3.2')]
noi = [n for n in build if n not in vechi]
verificari = [
    ('iese cu 0', r.returncode == 0),
    ('raman exact 10 backup-uri ale build-ului', len(build) == 10),
    ('backup-ul nou e printre ele, cu continutul iesirii', len(noi) == 1
        and open(os.path.join(R, 'backups', noi[0])).read() == 'nou'),
    ('s-au sters cele mai vechi', all(n not in ramase for n in vechi[:3])),
    ('alte fisiere din backups/ raman', all(n in ramase for n in altele)),
]
rau = 0
for nume, ok in verificari:
    print(('OK   ' if ok else 'RAU  ') + ' ' + nume)
    rau += not ok
if rau:
    print(r.stdout, r.stderr)
print('TOATE TESTELE AU TRECUT' if not rau else '%d PROBLEME' % rau)
sys.exit(1 if rau else 0)
