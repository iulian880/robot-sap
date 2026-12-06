"""Scriptul binder-ului Spares (v3.47): dublura, aprobarea, ordinea, unirea, dosarul si rezultat.txt.
Fisiere generate (PDF-uri cu numele lor ca text), fara date reale."""
import os, sys, shutil, tempfile, subprocess, time
from io import BytesIO
from pypdf import PdfWriter, PdfReader
from pypdf.generic import RectangleObject
from binder_spares import campuri_cerere_ep1

AICI = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(AICI, 'binder_spares.py')
FORM = 'VAT 20%_Commercial Spares Invoice Request Form_x'


def pdf(cale, text):
    """Un PDF de o pagina cu un text (pentru ordinea din binder)."""
    w = PdfWriter()
    p = w.add_blank_page(200, 100)
    from pypdf.generic import DecodedStreamObject, NameObject, DictionaryObject, ArrayObject
    s = DecodedStreamObject()
    s.set_data(('BT /F1 8 Tf 5 50 Td (%s) Tj ET' % text).encode('latin-1'))
    font = DictionaryObject({NameObject('/Type'): NameObject('/Font'), NameObject('/Subtype'): NameObject('/Type1'),
                             NameObject('/BaseFont'): NameObject('/Helvetica')})
    p[NameObject('/Resources')] = DictionaryObject({NameObject('/Font'): DictionaryObject({NameObject('/F1'): font})})
    p[NameObject('/Contents')] = w._add_object(s)
    with open(cale, 'wb') as f:
        w.write(f)


def lucru(rbga_pdf=True, export_markup=True, junk_in_tinta=True):
    d = tempfile.mkdtemp(prefix='binder_test_')
    a, x = os.path.join(d, 'atasamente'), os.path.join(d, 'pdf')
    os.makedirs(a); os.makedirs(x)
    for nume, cont in [(FORM + '.xlsx', b'FORM'), (FORM + '_c14a76.xlsx', b'FORM'),
                       ('Manual Invoice Request Checklist.xlsx', b'CHK'), ('New Mark-Up V2 2025 - Copy.xlsx', b'MU'),
                       ('Other.xlsx', b'OTH'), ('poza.png', b'PNG'), ('Notification #RBGA-1 - Approval.msg', b'nu e un email')]:
        open(os.path.join(a, nume), 'wb').write(cont)
    if rbga_pdf:
        pdf(os.path.join(a, 'RBGA-1.pdf'), 'APROBARE')
    pdf(os.path.join(a, 'PO_2.pdf'), 'PO')
    pdf(os.path.join(x, FORM + '.pdf'), 'FORMULAR')
    pdf(os.path.join(x, FORM + '_c14a76.pdf'), 'DUBLURA')
    pdf(os.path.join(x, 'Manual Invoice Request Checklist.pdf'), 'CHECKLIST')
    if export_markup:
        pdf(os.path.join(x, 'New Mark-Up V2 2025 - Copy.pdf'), 'MARKUP')
    pdf(os.path.join(x, 'Other.pdf'), 'ALTUL')
    tinta = os.path.join(d, 'Spares', 'AFC0000001 INB Spares Test')
    if junk_in_tinta:
        os.makedirs(tinta); open(os.path.join(tinta, 'vechi.txt'), 'w').write('x')
    return d, tinta


def ruleaza(d, tinta):
    r = subprocess.run([sys.executable, '-I', SCRIPT, d, tinta], capture_output=True, text=True, timeout=120)
    rez = open(os.path.join(d, 'rezultat.txt'), encoding='utf-8').read().split('\t') if os.path.exists(os.path.join(d, 'rezultat.txt')) else ['?']
    texte = []
    b = os.path.join(tinta, 'Binder1.pdf')
    if os.path.exists(b):
        try:
            texte = [pg.extract_text().strip() for pg in PdfReader(b).pages]
        except Exception:                           # binder-ul fals pus de test (nu e PDF)
            texte = ['(nu e PDF)']
    return r, rez + [''] * 4, texte


rau = []
def verifica(nume, ok, detalii=''):
    print(('OK    ' if ok else 'ESUAT ') + nume + ('' if ok else ' -> ' + str(detalii)))
    if not ok:
        rau.append(nume)


d, t = lucru()
r, rez, texte = ruleaza(d, t)
verifica('ordinea: formular, checklist, aprobare, PO, Mark-Up, alt Excel; dublura scoasa',
         texte == ['FORMULAR', 'CHECKLIST', 'APROBARE', 'PO', 'MARKUP', 'ALTUL'], (texte, r.stderr[-400:]))
verifica('fisierele existente din dosarul tichetului raman (nimic sters), Binder1.pdf scris',
         sorted(os.listdir(t)) == ['Binder1.pdf', 'vechi.txt'] if os.path.isdir(t) else False, os.listdir(t) if os.path.isdir(t) else 'lipseste')
verifica('rezultat.txt: OK, cale, 6 pagini', rez[0] == 'OK' and rez[1] == os.path.join(t, 'Binder1.pdf') and rez[2] == '6', rez)
verifica('nota: poza.png nu intra in binder', len(rez) > 3 and 'poza.png' in rez[3], rez)
verifica('cu RBGA ca PDF, emailul nu se citeste (nicio eroare de email in nota)', len(rez) > 3 and 'email' not in rez[3].lower(), rez)
shutil.rmtree(d)

d, t = lucru(rbga_pdf=False, export_markup=False, junk_in_tinta=False)
r, rez, texte = ruleaza(d, t)
verifica('fara RBGA (emailul nu se poate citi): binder fara aprobare + nota', rez[0] == 'OK' and 'fara aprobare RBGA' in rez[3]
         and texte == ['FORMULAR', 'CHECKLIST', 'PO', 'ALTUL'], (rez, texte))
verifica('Excel fara PDF exportat: sarit + nota', 'New Mark-Up V2 2025 - Copy.xlsx' in rez[3], rez)
shutil.rmtree(d)

# dubluri dupa continut: originalul cu sufix hex in nume (o data) nu dispare; "X (2).pdf" identic intra o singura data
d = tempfile.mkdtemp(prefix='binder_test_')
a, x = os.path.join(d, 'atasamente'), os.path.join(d, 'pdf')
os.makedirs(a); os.makedirs(x)
for nume in ('Commercial Spares Invoice Request Form_211126.xlsx', 'Commercial Spares Invoice Request Form_211126_c14a76.xlsx'):
    open(os.path.join(a, nume), 'wb').write(b'FORM')
pdf(os.path.join(x, 'Commercial Spares Invoice Request Form_211126.pdf'), 'FORMULAR')
pdf(os.path.join(x, 'Commercial Spares Invoice Request Form_211126_c14a76.pdf'), 'DUBLURA')
pdf(os.path.join(a, 'PO_2.pdf'), 'PO')
shutil.copy(os.path.join(a, 'PO_2.pdf'), os.path.join(a, 'PO_2 (2).pdf'))
t = os.path.join(d, 'Spares', 'AFC0000002 Dubluri')
os.makedirs(t)
open(os.path.join(t, 'AFC0000002 3005.pdf'), 'wb').write(b'%PDF final')
r, rez, texte = ruleaza(d, t)
verifica('dubluri dupa continut: formularul cu data in nume ramane o data, PO-ul identic o singura data',
         texte == ['FORMULAR', 'PO'], (texte, rez))
verifica('binder-ul final redenumit din dosar ramane', os.path.exists(os.path.join(t, 'AFC0000002 3005.pdf')), os.listdir(t))
shutil.rmtree(d)

# nimic de pus in binder: EROARE, iar un Binder1.pdf bun de dinainte ramane neatins
d = tempfile.mkdtemp(prefix='binder_test_')
os.makedirs(os.path.join(d, 'atasamente')); os.makedirs(os.path.join(d, 'pdf'))
open(os.path.join(d, 'atasamente', 'poza.png'), 'wb').write(b'PNG')
t = os.path.join(d, 'Spares', 'AFC0000003 Gol')
os.makedirs(t)
open(os.path.join(t, 'Binder1.pdf'), 'wb').write(b'%PDF bun')
r, rez, texte = ruleaza(d, t)
verifica('nimic de pus in binder: EROARE, Binder1.pdf de dinainte neatins',
         rez[0] == 'EROARE' and open(os.path.join(t, 'Binder1.pdf'), 'rb').read() == b'%PDF bun', rez)
shutil.rmtree(d)

d = tempfile.mkdtemp(prefix='binder_test_')
r, rez, texte = ruleaza(d, os.path.join(d, 'Spares', 'X'))
verifica('dosar de lucru fara atasamente: EROARE in rezultat.txt, iesire 1', rez[0] == 'EROARE' and r.returncode == 1, (rez, r.returncode))
shutil.rmtree(d)

# ---- v3.48: modurile pentru factura EP1 (verifica / final / uneste) ----
def mod(*args):
    return subprocess.run([sys.executable, '-I', SCRIPT] + list(args), capture_output=True, text=True, timeout=120)


def pagini(cale):
    return [pg.extract_text().strip() for pg in PdfReader(cale).pages]


def unire(cale, texte):
    w = PdfWriter()
    for t in texte:
        tmp = cale + '.%d.pdf' % len(w.pages)
        pdf(tmp, t)
        w.add_page(PdfReader(tmp).pages[0])
        os.remove(tmp)
    with open(cale, 'wb') as f:
        w.write(f)


d = tempfile.mkdtemp(prefix='binder_ep1_')
fact = os.path.join(d, 'EP1.123.USER.pdf')
pdf(fact, 'Invoice 1800000001 dated')
r = mod('verifica', fact, '1800000001')
verifica('verifica: numarul e in PDF -> OK, iesire 0', r.returncode == 0 and r.stdout.strip() == 'OK', (r.returncode, r.stdout, r.stderr[-200:]))
r = mod('verifica', fact, '1800000002')
verifica('verifica: alt numar -> iesire 1', r.returncode == 1, (r.returncode, r.stdout))
r = mod('verifica', fact, '18000')
verifica('verifica: doar o parte din numar nu ajunge -> iesire 1', r.returncode == 1, (r.returncode, r.stdout))
r = mod('verifica', fact, ' ')
verifica('verifica: numar gol -> iesire 1 (nu se potriveste cu orice)', r.returncode == 1, (r.returncode, r.stdout))
stricat = os.path.join(d, 'stricat.pdf')
open(stricat, 'wb').write(b'nu e pdf')
r = mod('verifica', stricat, '1800000001')
verifica('verifica: PDF stricat -> EROARE, iesire 2', r.returncode == 2 and r.stdout.startswith('EROARE'), (r.returncode, r.stdout))

tinta = os.path.join(d, 'AFC0000001 Test')
os.makedirs(tinta)
binder = os.path.join(tinta, 'Binder1.pdf')
unire(binder, ['FORMULAR VECHI', 'CHECKLIST', 'APROBARE'])
pag = os.path.join(d, 'formular_nou.pdf')
pdf(pag, 'FORMULAR CU 1800000001')
dest = os.path.join(tinta, '1800000001_AFC0000001.pdf')
r = mod('final', binder, pag, dest)
verifica('final: prima pagina inlocuita, restul la fel, iesire 0',
         r.returncode == 0 and os.path.exists(dest) and pagini(dest) == ['FORMULAR CU 1800000001', 'CHECKLIST', 'APROBARE'],
         (r.returncode, r.stdout, os.path.exists(dest) and pagini(dest)))
verifica('final: Binder1.pdf scos din acelasi dosar', not os.path.exists(binder), os.listdir(tinta))

binder2 = os.path.join(d, 'alt', 'Binder1.pdf')
os.makedirs(os.path.dirname(binder2))
unire(binder2, ['F1', 'F2', 'CHECKLIST'])
pag2 = os.path.join(d, 'doua.pdf')
unire(pag2, ['N1', 'N2'])
dest2 = os.path.join(tinta, 'doua_pagini.pdf')
r = mod('final', binder2, pag2, dest2)
verifica('final: formular de 2 pagini inlocuieste primele 2', r.returncode == 0 and pagini(dest2) == ['N1', 'N2', 'CHECKLIST'],
         (r.returncode, r.stdout))
verifica('final: Binder1.pdf din alt dosar ramane', os.path.exists(binder2))

r = mod('final', os.path.join(d, 'lipsa.pdf'), pag, os.path.join(tinta, 'x.pdf'))
verifica('final: binder lipsa -> EROARE, iesire 1, nimic scris',
         r.returncode == 1 and r.stdout.startswith('EROARE') and not os.path.exists(os.path.join(tinta, 'x.pdf')), (r.returncode, r.stdout))

tabel = os.path.join(d, 'tabel.pdf')
pdf(tabel, 'TABEL PRODUSE')
nr = os.path.join(tinta, '1800000001.pdf')
shutil.copy(fact, nr)
r = mod('uneste', nr, nr, tabel)
verifica('uneste: factura prima, tabelul dupa, in acelasi fisier', r.returncode == 0 and pagini(nr) == ['Invoice 1800000001 dated', 'TABEL PRODUSE'],
         (r.returncode, r.stdout))
verifica('uneste: niciun fisier temporar ramas', sorted(os.listdir(tinta)) == ['1800000001.pdf', '1800000001_AFC0000001.pdf', 'doua_pagini.pdf'],
         os.listdir(tinta))
r = mod('uneste', os.path.join(tinta, 'y.pdf'), nr, stricat)
verifica('uneste: un PDF stricat -> EROARE, iesire 1, nimic scris',
         r.returncode == 1 and not os.path.exists(os.path.join(tinta, 'y.pdf')), (r.returncode, r.stdout))
with open(nr, 'rb') as h:
    anterior = h.read()
r = mod('uneste', nr, fact, stricat)
with open(nr, 'rb') as h:
    verifica('tabel invalid la reluare: factura completa ramane identica', r.returncode == 1 and h.read() == anterior)
gol = os.path.join(d, 'gol.pdf')
unire(gol, [])
r = mod('uneste', nr, fact, gol)
with open(nr, 'rb') as h:
    verifica('tabel cu zero pagini: factura completa ramane identica', r.returncode == 1 and h.read() == anterior)
r = mod('uneste', nr, fact, tabel)
verifica('reluare din PDF-ul Outlook: tabelul apare o singura data',
         r.returncode == 0 and pagini(nr) == ['Invoice 1800000001 dated', 'TABEL PRODUSE'])
r = mod('verifica', fact)
verifica('mod cu argumente gresite -> iesire 2', r.returncode == 2, r.returncode)

# v3.57: formular Chargeable marcat prin formular.txt (orice nume de fisier, chiar cu dublura) -> pagina 1;
# uneste cu un singur PDF (Chargeable fara tabel) publica atomic.
d2 = tempfile.mkdtemp(prefix='binder_chg_')
a2, x2 = os.path.join(d2, 'atasamente'), os.path.join(d2, 'pdf')
os.makedirs(a2); os.makedirs(x2)
for nume in ('New Invoice_Template.xlsx', 'New Invoice_Template_a1b2c3.xlsx'):
    open(os.path.join(a2, nume), 'wb').write(b'CHG_FORM')
open(os.path.join(d2, 'formular.txt'), 'w', encoding='utf-8').write('New Invoice_Template.xlsx\nNew Invoice_Template_a1b2c3.xlsx\n')
pdf(os.path.join(x2, 'New Invoice_Template.pdf'), 'FORMULAR_CHG')
pdf(os.path.join(x2, 'New Invoice_Template_a1b2c3.pdf'), 'DUBLURA_CHG')
pdf(os.path.join(a2, 'AAA_Quote.pdf'), 'QUOTE')
pdf(os.path.join(a2, 'RBGA-9.pdf'), 'APROBARE')
t2 = os.path.join(d2, '3rdPartyHCGB', 'AFC0000009 INB Chargeable')
r2, rez2, texte2 = ruleaza(d2, t2)
verifica('Chargeable (formular.txt): formularul cu nume oarecare e pe pagina 1, dublura scoasa',
         rez2[0] == 'OK' and texte2 == ['FORMULAR_CHG', 'APROBARE', 'QUOTE'], (rez2, texte2))
nr_chg = os.path.join(t2, '1800000009.pdf')
r3 = mod('uneste', nr_chg, fact)
verifica('uneste cu 1 PDF (Chargeable fara tabel): publicat atomic',
         r3.returncode == 0 and pagini(nr_chg) == ['Invoice 1800000001 dated'], (r3.returncode, r3.stdout))
shutil.rmtree(d2)

# v3.73: JackR_EP1 - formularul VO marcat in formular.txt pe pagina 1, checklist-ul cu prefix de client pe pagina 2,
# apoi PDF-urile (PO, formularul semnat) in ordine alfabetica.
d3 = tempfile.mkdtemp(prefix='binder_jr_')
a3, x3 = os.path.join(d3, 'atasamente'), os.path.join(d3, 'pdf')
os.makedirs(a3); os.makedirs(x3)
open(os.path.join(a3, 'Client VO Invoice Request Form.xlsx'), 'wb').write(b'JR_FORM')
open(os.path.join(a3, 'Client Manual Invoice Request Checklist - Copy.xlsx'), 'wb').write(b'JR_CHK')
open(os.path.join(d3, 'formular.txt'), 'w', encoding='utf-8').write('Client VO Invoice Request Form.xlsx\n')
pdf(os.path.join(x3, 'Client VO Invoice Request Form.pdf'), 'FORMULAR_JR')
pdf(os.path.join(x3, 'Client Manual Invoice Request Checklist - Copy.pdf'), 'CHECKLIST_JR')
pdf(os.path.join(a3, 'Client PO 4700000001.pdf'), 'PO_JR')
pdf(os.path.join(a3, 'Signed Client VO Invoice Request Form.pdf'), 'SEMNAT_JR')
t3 = os.path.join(d3, '3rdPartyHCGB', 'AFC0000010 Client VO')
r4, rez4, texte4 = ruleaza(d3, t3)
verifica('JackR_EP1: formularul, checklist-ul cu prefix de client, apoi PO-ul si formularul semnat',
         rez4[0] == 'OK' and texte4 == ['FORMULAR_JR', 'CHECKLIST_JR', 'PO_JR', 'SEMNAT_JR'], (rez4, texte4))
# v3.79 (N2): la o rulare noua, fisierele robotului deja atasate pe tichet (factura <nr>.pdf si binder-ul final
# <nr>_<tichet>.pdf) nu intra in binder; un PDF cu nume de numar care nu e al robotului (de ex. un PO) ramane
pdf(os.path.join(a3, '1800000009.pdf'), 'FACTURA_VECHE')
pdf(os.path.join(a3, '1800000009_AFC0000010.pdf'), 'BINDER_VECHI')
pdf(os.path.join(a3, '4700000002.pdf'), 'PO_NUMERIC')
os.remove(os.path.join(t3, 'Binder1.pdf'))
r5, rez5, texte5 = ruleaza(d3, t3)
verifica('N2: factura si binder-ul final vechi ale robotului nu intra; PO-ul cu nume de numar ramane',
         rez5[0] == 'OK' and texte5 == ['FORMULAR_JR', 'CHECKLIST_JR', 'PO_NUMERIC', 'PO_JR', 'SEMNAT_JR'], (rez5, texte5))
verifica('N2: nota spune ce fisiere ale robotului au fost sarite',
         '1800000009.pdf' in rez5[3] and '1800000009_AFC0000010.pdf' in rez5[3], rez5)
t4 = os.path.join(d3, '3rdPartyHCGB', 'AFC0000099 Alt tichet')
r6, rez6, texte6 = ruleaza(d3, t4)
verifica('N2: binder-ul final al altui tichet nu e sarit (doar al acestui tichet)',
         rez6[0] == 'OK' and 'BINDER_VECHI' in texte6 and 'FACTURA_VECHE' in texte6, (rez6, texte6))
shutil.rmtree(d3)
shutil.rmtree(d)

# v3.79 (I3 / I5): modul mediu: pypdf e in .venv -> OK, iesire 0; fara pypdf -> EROARE, iesire 3
r = mod('mediu')
verifica('mediu: pypdf prezent -> OK, iesire 0', r.returncode == 0 and r.stdout.startswith('OK'), (r.returncode, r.stdout))
fara = tempfile.mkdtemp(prefix='fara_pypdf_')
open(os.path.join(fara, 'pypdf.py'), 'w').write('raise ImportError("pypdf lipsa (test)")\n')
r = subprocess.run([sys.executable, SCRIPT, 'mediu'], capture_output=True, text=True, timeout=60,
                   env=dict(os.environ, PYTHONPATH=fara))
verifica('mediu: pypdf lipsa -> EROARE, iesire 3', r.returncode == 3 and r.stdout.startswith('EROARE'), (r.returncode, r.stdout))
shutil.rmtree(fara)

# Cerere PDF scanata. Textul de test simuleaza randurile produse de Tesseract, fara date reale.
scan = '''Invoice Number:
INVOICE REQUEST FORM
Account Number: (if app.) 36000001
Contact Name/Reference No: Test Contact
General Ledger Code: 1440000001
Cost Centre 550001
Amount: \u00a3
Net \u00a3 2,000
VAT \u00a3 400.00
Gross \u00a3 2,400.00
Text/description to be entered on _Replacement pack / Handling
invoice:
Please tick if for a service in the EU
VAT Directive
'''
fields = campuri_cerere_ep1(scan)
verifica('JosefE_EP1: campuri, sume si textul facturii',
         fields == ('36000001', '1440000001', '550001', 'GBP', '2000.00', '400.00', '2400.00',
                    'Test Contact', 'Replacement pack / Handling'), fields)
verifica('JosefE_EP1: textul OCR cu CRLF (Tesseract pe Windows) da aceleasi campuri (v3.94)',
         campuri_cerere_ep1(scan.replace('\n', '\r\n')) == fields)
for problema, invalid in (
    ('alta denumire', scan.replace('INVOICE REQUEST FORM', 'ORDER FORM')),
    ('deja facturat', scan.replace('Invoice Number:', 'Invoice Number: 1800000001')),
    ('cifra neclara', scan.replace('1440000001', '14400000O1')),
    ('total gresit', scan.replace('2,400.00', '2,900.00')),
    ('monede amestecate', scan.replace('Gross \u00a3', 'Gross EUR')),
):
    try:
        campuri_cerere_ep1(invalid)
    except ValueError:
        verifica('JosefE_EP1: respinge ' + problema, True)
    else:
        verifica('JosefE_EP1: respinge ' + problema, False)

d, t = lucru()
cerere = os.path.join(d, 'cerere_principala.pdf')
unire(cerere, ['CERERE', 'SEMNATURA'])
shutil.copyfile(cerere, os.path.join(d, 'atasamente', 'Request.pdf'))
r, rez, texte = ruleaza(d, t)
verifica('Binder JosefE_EP1: scanul complet este primul si intra o singura data',
         r.returncode == 0 and texte[:2] == ['CERERE', 'SEMNATURA'] and texte.count('CERERE') == 1, (rez, texte))
final = os.path.join(t, '1800000001_AFC0000001.pdf')
r = mod('final', os.path.join(t, 'Binder1.pdf'), cerere, final)
verifica('Binder final JosefE_EP1: pastreaza ambele pagini scanate si anexele',
         r.returncode == 0 and pagini(final) == texte and os.path.exists(cerere), (r.returncode, r.stdout))
shutil.rmtree(d)

# v3.92: instalarea automata de la PORNESTE (modul dependinte), fara retea si fara instalari reale
import hashlib, time
import binder_spares as bs

local = r'C:\Users\Test User\AppData\Local'
cand = bs.candidati_tesseract({'ProgramFiles': r'C:\Program Files', 'LOCALAPPDATA': local})
verifica('dependinte: Tesseract cautat in Program Files si in LOCALAPPDATA (instalarea pentru utilizator)',
         cand == [r'C:\Program Files\Tesseract-OCR\tesseract.exe', local + r'\Programs\Tesseract-OCR\tesseract.exe',
                  local + r'\Tesseract-OCR\tesseract.exe'], cand)
verifica('dependinte: dosarul lui Tesseract din registru (InstallLocation, UninstallString cu si fara ghilimele)',
         bs.dosar_tesseract('', '"%s\\Programs\\Tesseract-OCR\\uninstall.exe" /S' % local) == local + r'\Programs\Tesseract-OCR'
         and bs.dosar_tesseract('D:\\Tess\\', 'x') == r'D:\Tess'
         and bs.dosar_tesseract('', r'C:\Tess OCR\uninstall.exe') == r'C:\Tess OCR' and bs.dosar_tesseract('', '') == '')
verifica('dependinte: proxy-ul Windows (PAC) din raspunsul PowerShell',
         bs.proxy_din_raspuns('http://proxy.firma.test:8080/\r\n', bs.PYPI) == 'http://proxy.firma.test:8080'
         and bs.proxy_din_raspuns('https://pypi.org/simple/pip/', bs.PYPI) == ''
         and bs.proxy_din_raspuns('', bs.PYPI) is None and bs.proxy_din_raspuns('Exception calling GetProxy', bs.PYPI) is None)
c1 = bs.comanda_pip('Pillow', 'http://proxy.firma.test:8080', venv=False)
c2 = bs.comanda_pip('pypdf', '', venv=True)
verifica('dependinte: pip --user prin proxy (in venv fara --user, direct fara --proxy)',
         c1[1:4] == ['-m', 'pip', 'install'] and '--user' in c1 and c1[c1.index('--proxy') + 1] == 'http://proxy.firma.test:8080'
         and c1[-1] == 'Pillow' and '--user' not in c2 and '--proxy' not in c2 and c2[-1] == 'pypdf', (c1, c2))
verifica('dependinte: motivul scurt al lui pip',
         bs.motiv_pip('Collecting x\nERROR: Could not find a version that satisfies the requirement x\n') ==
         'ERROR: Could not find a version that satisfies the requirement x'
         and 'autentificare' in bs.motiv_pip('ProxyError: Tunnel connection failed: 407 Proxy Authentication Required'))
verifica('dependinte: instalatorul NSIS cu /S si /D= ultimul, fara ghilimele (si cu spatii)',
         bs.comanda_tesseract(r'C:\Temp\a\setup.exe', local + r'\Programs\Tesseract-OCR') ==
         '"C:\\Temp\\a\\setup.exe" /S /D=' + local + r'\Programs\Tesseract-OCR')
verifica('dependinte: instalatorul Tesseract fixat (versiune si SHA-256)',
         bs.TESSERACT_URL.endswith('/tesseract-ocr-w64-setup-5.5.3.20260724.exe') and len(bs.TESSERACT_SHA256) == 64)

d = tempfile.mkdtemp(prefix='dependinte_test_')
sursa = os.path.join(d, 'sursa.bin')
open(sursa, 'wb').write(b'instalator de proba ' * 1000)
suma = hashlib.sha256(open(sursa, 'rb').read()).hexdigest()
import urllib.request as _ur
url = 'file:' + _ur.pathname2url(sursa)
pasi = []
bs.descarca(url, os.path.join(d, 'bun.exe'), suma, '', pasi.append)
verifica('dependinte: descarcarea cu suma SHA-256 buna', open(os.path.join(d, 'bun.exe'), 'rb').read() == open(sursa, 'rb').read() and pasi)
try:
    bs.descarca(url, os.path.join(d, 'rau.exe'), '0' * 64, '', pasi.append)
    verifica('dependinte: instalatorul cu alta suma SHA-256 e respins', False)
except ValueError as e:
    verifica('dependinte: instalatorul cu alta suma SHA-256 e respins', 'SHA-256' in str(e), e)

lacat = os.path.join(d, 'instalare.lacat')
open(lacat, 'w').close()
inst, motive = bs.instaleaza_lipsuri(['Tesseract'], pasi.append, lacat)
verifica('dependinte: o a doua instalare asteapta lacatul primei', inst == [] and 'inca ruleaza' in motive[0] and os.path.exists(lacat), motive)
os.utime(lacat, (time.time() - 3600, time.time() - 3600))
inst, motive = bs.instaleaza_lipsuri(['Tesseract'], pasi.append, lacat)
verifica('dependinte: lacatul vechi e uitat, iar dupa instalare dispare',
         inst == [] and motive and motive[0].startswith('Tesseract: ') and not os.path.exists(lacat), motive)

rez = os.path.join(d, 'rezultat.txt')
r = mod('dependinte', rez)
rand = open(rez, encoding='utf-8').read().split('\t') if os.path.exists(rez) else ['?']
verifica('dependinte: doar verificarea scrie OK / LIPSA si progresul, pypdf si extract-msg gasite in .venv',
         rand[0] in ('OK', 'LIPSA') and r.returncode == (0 if rand[0] == 'OK' else 1) and os.path.exists(rez + '.stare')
         and (rand[0] == 'OK' or ('pypdf' not in rand[1] and 'extract-msg' not in rand[1])), (r.returncode, rand))

# v3.93: dependinte.ok (Excel nu mai verifica la deschiderile urmatoare), instalare.log, lacatul asteptat, ceasul instalarii
import threading


def viu(pid):
    try:
        with open('/proc/%d/stat' % pid) as f:
            return f.read().rsplit(')', 1)[-1].split()[0] != 'Z'
    except OSError:
        pass
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


local_test = os.path.join(d, 'local')
marcaj = os.path.join(local_test, 'RobotSAP', 'dependinte.ok')
jurnal = os.path.join(local_test, 'RobotSAP', 'instalare.log')
vechi_local = os.environ.get('LOCALAPPDATA')
os.environ['LOCALAPPDATA'] = local_test
try:
    bs.marcheaza_dependinte(True)
    text = open(marcaj, encoding='utf-8').read() if os.path.exists(marcaj) else ''
    verifica('dependinte: totul gata -> dependinte.ok = OK<TAB>MARCAJ<TAB>data',
             text.startswith('OK\t' + bs.MARCAJ + '\t') and text.count('\t') == 2, text)
    bs.marcheaza_dependinte(False)
    text = open(jurnal, encoding='utf-8').read() if os.path.exists(jurnal) else ''
    verifica('dependinte: un pachet lipsa sterge dependinte.ok (si o spune in instalare.log)',
             not os.path.exists(marcaj) and 'dependinte.ok' in text, text)
    rez = os.path.join(d, 'rezultat2.txt')
    r = mod('dependinte', rez)
    rand = open(rez, encoding='utf-8').read().split('\t') if os.path.exists(rez) else ['?']
    text = open(jurnal, encoding='utf-8').read() if os.path.exists(jurnal) else ''
    verifica('dependinte: instalare.log are pornirea, etapele si rezultatul; dependinte.ok doar daca totul e gata',
             'pornesc verificarea' in text and 'verific pachetele Python' in text and 'rezultat: ' + rand[0] in text
             and os.path.exists(marcaj) == (rand[0] == 'OK'), (rand, text[-400:]))
finally:
    if vechi_local is None:
        del os.environ['LOCALAPPDATA']
    else:
        os.environ['LOCALAPPDATA'] = vechi_local

lacat = os.path.join(d, 'al_doilea.lacat')
open(lacat, 'w').close()
threading.Timer(1, os.remove, (lacat,)).start()
pasi = []
inst, motive = bs.instaleaza_lipsuri(['Tesseract'], pasi.append, lacat, asteptare=20)
verifica('dependinte: asteapta instalarea pornita mai devreme, apoi verifica din nou ce lipseste',
         any(x.startswith('astept instalarea') for x in pasi) and any(x.startswith('verific Tesseract') for x in pasi)
         and not os.path.exists(lacat) and bs.LACATE == [], (pasi[:4], motive))

copil = os.path.join(d, 'copil.py')
with open(copil, 'w') as f:
    f.write('import os, sys, time\nopen(sys.argv[1], "w").write(str(os.getpid()))\ntime.sleep(60)\n')
proba = os.path.join(d, 'ceas_dep.py')
with open(proba, 'w') as f:
    f.write('import sys\nsys.path.insert(0, %r)\nimport binder_spares as b\n'
            'def lent(progres=None):\n    progres("verific Tesseract OCR (cu limba engleza)...")\n'
            '    b.ruleaza([sys.executable, "-I", sys.argv[2], sys.argv[3]], 60)\n'
            'b.lipsuri = lent\nsys.exit(b.mod_dependinte(sys.argv[1], True, 2))\n' % AICI)
rez = os.path.join(d, 'dep_ceas.txt')
pid_copil = os.path.join(d, 'copil.pid')
inceput = time.time()
r = subprocess.run([sys.executable, '-I', proba, rez, copil, pid_copil], capture_output=True, text=True, timeout=60,
                   env=dict(os.environ, LOCALAPPDATA=local_test))
durata = time.time() - inceput
rand = open(rez, encoding='utf-8').read() if os.path.exists(rez) else ''
pid = int(open(pid_copil).read()) if os.path.exists(pid_copil) else 0
oprit = False
for _ in range(50):
    if pid and not viu(pid):
        oprit = True
        break
    time.sleep(0.1)
text = open(jurnal, encoding='utf-8').read() if os.path.exists(jurnal) else ''
verifica('dependinte: ceasul opreste instalarea blocata (si procesul copil), spune etapa si o scrie in instalare.log',
         r.returncode == 1 and durata < 15 and oprit and rand == 'EROARE\tinstalarea automata nu a terminat in 2 s '
         '(ramas la: verific Tesseract OCR (cu limba engleza)...)' and 'nu a terminat in 2 s' in text
         and not os.path.exists(marcaj), (r.returncode, round(durata, 1), oprit, rand, r.stderr[-300:]))
shutil.rmtree(d)

# v3.93: OCR fara Excel blocat: imaginea Flate + predictor PNG decodata de Pillow, micsorarea, ceasul care opreste OCR-ul
import struct as _struct, zlib as _zlib
from PIL import Image
from pypdf.generic import (ArrayObject, DecodedStreamObject, DictionaryObject, NameObject, NumberObject,
                           StreamObject)


def pdf_cu_imagine(cale, imagine, flate_predictor=True):
    """Un PDF de o pagina cu imaginea ca XObject: Flate + predictor PNG (IDAT-ul unui PNG facut de Pillow)."""
    png = BytesIO()
    imagine.save(png, format='PNG')
    date, poz = b'', 8
    brut = png.getvalue()
    while poz < len(brut):
        lung, = _struct.unpack('>I', brut[poz:poz + 4])
        if brut[poz + 4:poz + 8] == b'IDAT':
            date += brut[poz + 8:poz + 8 + lung]
        poz += 12 + lung
    culori = 1 if imagine.mode == 'L' else 3
    w = PdfWriter()
    p = w.add_blank_page(imagine.size[0], imagine.size[1])
    s = StreamObject()
    s._data = date
    s.update({NameObject('/Type'): NameObject('/XObject'), NameObject('/Subtype'): NameObject('/Image'),
              NameObject('/Width'): NumberObject(imagine.size[0]), NameObject('/Height'): NumberObject(imagine.size[1]),
              NameObject('/BitsPerComponent'): NumberObject(8),
              NameObject('/ColorSpace'): NameObject('/DeviceGray' if culori == 1 else '/DeviceRGB'),
              NameObject('/Filter'): ArrayObject([NameObject('/FlateDecode')]),
              NameObject('/DecodeParms'): DictionaryObject({NameObject('/Predictor'): NumberObject(15),
                                                            NameObject('/Colors'): NumberObject(culori),
                                                            NameObject('/BitsPerComponent'): NumberObject(8),
                                                            NameObject('/Columns'): NumberObject(imagine.size[0])})})
    continut = DecodedStreamObject()
    continut.set_data(b'q %d 0 0 %d 0 0 cm /Im0 Do Q' % imagine.size)
    p[NameObject('/Resources')] = DictionaryObject({NameObject('/XObject'): DictionaryObject({NameObject('/Im0'): w._add_object(s)})})
    p[NameObject('/Contents')] = w._add_object(continut)
    with open(cale, 'wb') as f:
        w.write(f)


d = tempfile.mkdtemp(prefix='ocr_test_')
for mod_culoare in ('L', 'RGB'):
    original = Image.effect_noise((300, 200), 80).convert(mod_culoare)
    cale = os.path.join(d, 'scan_%s.pdf' % mod_culoare)
    pdf_cu_imagine(cale, original)
    pagina = PdfReader(cale).pages[0]
    rapida = bs.imagine_scan(pagina)
    lenta = pagina.images[0].image
    verifica('OCR %s: Flate + predictor PNG decodat de Pillow, aceiasi pixeli ca pypdf' % mod_culoare,
             rapida.mode == original.mode and rapida.tobytes() == original.tobytes() == lenta.tobytes(),
             (rapida.mode, rapida.size))

mare = Image.new('L', (4960, 7016), 255)
cale = os.path.join(d, 'scan_mare.pdf')
pdf_cu_imagine(cale, mare)
pagina = PdfReader(cale).pages[0]
inceput = time.time()
imagine = bs.imagine_scan(pagina)
octeti, marime = bs.pregateste_ocr(imagine)
durata = time.time() - inceput
verifica('OCR: scanul de 600 dpi (4960x7016) se decodeaza repede si se micsoreaza la ~300 dpi',
         imagine.size == (4960, 7016) and max(marime) == bs.LATURA_OCR and durata < 15, (marime, round(durata, 1)))
mic, marime_mica = bs.pregateste_ocr(Image.new('RGB', (1240, 1754), 'white'), 90)
verifica('OCR: imaginea mica ramane la fel (doar rotita), RGBA devine RGB',
         marime_mica == (1754, 1240) and Image.open(BytesIO(mic)).mode == 'RGB'
         and Image.open(BytesIO(bs.pregateste_ocr(Image.new('RGBA', (10, 10)))[0])).mode == 'RGB')

proba = os.path.join(d, 'ceas.py')
with open(proba, 'w') as f:
    f.write('import sys, time\nsys.path.insert(0, %r)\nimport binder_spares as b\n'
            'def lent(cale, progres):\n    progres("Tesseract citeste scanul")\n    time.sleep(30)\n'
            'b.citeste_cerere_ep1 = lent\nsys.exit(b.mod_ocr_ep1("x.pdf", sys.argv[1], 2))\n' % AICI)
rez = os.path.join(d, 'campuri.txt')
inceput = time.time()
r = subprocess.run([sys.executable, '-I', proba, rez], capture_output=True, text=True, timeout=60)
durata = time.time() - inceput
rand = open(rez, encoding='utf-8').read() if os.path.exists(rez) else ''
verifica('OCR: ceasul opreste scriptul blocat si spune etapa (Excel nu mai asteapta la nesfarsit)',
         r.returncode == 1 and durata < 15 and rand == 'EROARE\tOCR: nu a terminat in 2 s (ramas la: Tesseract citeste scanul)'
         and open(rez + '.pid').read().strip().isdigit(), (r.returncode, round(durata, 1), rand, r.stderr[-300:]))
rez2 = os.path.join(d, 'campuri2.txt')
local_ocr = os.path.join(d, 'local')
vechi_local = os.environ.get('LOCALAPPDATA')
os.environ['LOCALAPPDATA'] = local_ocr
try:
    r = mod('ocr_ep1', os.path.join(d, 'scan_L.pdf'), rez2)
finally:
    if vechi_local is None:
        del os.environ['LOCALAPPDATA']
    else:
        os.environ['LOCALAPPDATA'] = vechi_local
rand = open(rez2, encoding='utf-8').read() if os.path.exists(rez2) else ''
verifica('OCR: o eroare obisnuita scrie rezultatul o singura data si iese repede',
         r.returncode == 1 and rand.startswith('EROARE\tOCR: ') and os.path.exists(rez2 + '.pid'), (r.returncode, rand))
jurnal_ocr = os.path.join(local_ocr, 'RobotSAP', 'ocr.log')
text = open(jurnal_ocr, encoding='utf-8').read() if os.path.exists(jurnal_ocr) else ''
verifica('OCR: ocr.log are pornirea si motivul erorii (v3.94)',
         'pornesc OCR' in text and 'rezultat: EROARE | OCR: ' in text, text[-300:])
shutil.rmtree(d)

print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
