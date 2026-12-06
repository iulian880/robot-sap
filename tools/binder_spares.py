"""Robot SAP - binder-ul unui tichet Spares (v3.47) si fisierele facturii EP1 (v3.48).

Folosire:  py -3 binder_spares.py <lucru> <dosar_tinta>
  <lucru>\\atasamente\\*   atasamentele tichetului, asa cum vin din ServiceNow
  <lucru>\\pdf\\<baza>.pdf  fisierele Excel tiparite de robot cu Excel (potrivite pe pagina)
Scrie <dosar_tinta>\\Binder1.pdf (alte fisiere din dosar nu se ating) si <lucru>\\rezultat.txt:
  OK<TAB><cale binder><TAB><pagini><TAB><note>   sau   EROARE<TAB><mesaj>
Ordinea: formularul (Spares, Chargeable sau JackR_EP1), checklist-ul, aprobarile RBGA, celelalte PDF-uri, Mark-Up, alte Excel-uri.
Fisierele cu acelasi continut intra o singura data (se pastreaza numele fara sufix _<6 hex> / " (2)"). Emailul .msg nu intra; din el
se iau RBGA-*.pdf doar daca aprobarea nu e si ca PDF separat.

Moduri pentru factura EP1 (raspuns pe stdout, codul de iesire spune rezultatul):
  verifica <pdf> <numar>          OK, iesire 0 daca numarul (intreg) e in textul PDF-ului; 1 daca nu; 2 la eroare
  final <binder> <pagina> <dest>  dest = binder-ul cu primele pagini inlocuite de <pagina> (formularul cu numarul);
                                  Binder1.pdf se sterge daca dest e in acelasi dosar; iesire 0 / 1
  uneste <dest> <pdf> <pdf>...    dest = PDF-urile unul dupa altul (dest poate fi si primul dintre ele); iesire 0 / 1
  mediu                           v3.79: pypdf se poate folosi? iesire 0 (da) / 3 (lipseste pypdf); extract-msg doar ca nota
  ocr_ep1 <pdf> <rezultat>         citeste Invoice Request Form scanat, cu Tesseract; rezultat UTF-8, iesire 0 / 1
                                  (v3.93: si <rezultat>.pid / .stare cat lucreaza; se opreste singur dupa 120 s)
  dependinte <rezultat> [instaleaza]  v3.92: pypdf, Pillow, extract-msg si Tesseract (eng); cu instaleaza, pune ce
                                  lipseste (pip --user, Tesseract pentru utilizator); rezultat UTF-8, iesire 0 / 1
                                  (v3.93: pornit in fundal; .pid / .stare, jurnal in %LOCALAPPDATA%\\RobotSAP\\instalare.log,
                                  oprire singura dupa 14 minute; totul gata -> dependinte.ok, Excel nu mai verifica)
Fisierele robotului deja atasate pe tichet (<nr>_<tichet>.pdf si <nr>.pdf langa el) nu intra in binder (v3.79).
Fisierul tinta se scrie intai ca <dest>.nou si se muta peste dest doar daca totul a mers.
"""
import hashlib
import importlib.util
import ntpath
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import zlib
from decimal import Decimal
from io import BytesIO

FORMULAR = 'commercial spares invoice request form'
CHECKLIST = 'manual invoice request checklist'   # v3.73: oriunde in nume (si cu prefix de client)
MARKUP = 'new mark-up'
EXCEL = ('.xlsx', '.xlsm', '.xls')
FARA_FEREASTRA = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
# v3.93: OCR-ul nu mai tine Excel la nesfarsit: se opreste singur dupa LIMITA_OCR secunde (Excel asteapta OCR_LIMITA_SEC
# = 150 s), Tesseract dupa TESSERACT_SEC; imaginile mai mari de LATURA_OCR px se micsoreaza (~300 dpi pe A4).
LIMITA_OCR = 120
TESSERACT_SEC = 60
LATURA_OCR = 3600
COPII = []
# v3.92: instalarea automata (Panou: PORNESTE). Pachetele pip ale robotului, cu modulul lor, in ordinea instalarii.
PACHETE = (('pypdf', 'pypdf'), ('Pillow', 'PIL'), ('extract-msg', 'extract_msg'))
# Instalatorul Tesseract (UB Mannheim, NSIS) de pe pagina oficiala; suma SHA-256 verificata la 01.12.2026.
TESSERACT_URL = ('https://github.com/tesseract-ocr/tesseract/releases/download/5.5.3/'
                 'tesseract-ocr-w64-setup-5.5.3.20260724.exe')
TESSERACT_SHA256 = 'bee9e3434bd94fd65387d9be28cd467a41f61b1275383b55b0f59a1331270ae4'
PYPI = 'https://pypi.org/simple/pip/'
TESSERACT_CHEIE = r'Software\Microsoft\Windows\CurrentVersion\Uninstall\Tesseract-OCR'
# v3.93: instalarea automata se opreste singura dupa atat (Excel o asteapta cel mult 900 s, DEP_LIMITA_SEC)
LIMITA_DEPENDINTE = 840
# v3.93: continutul lui dependinte.ok (BinderLogica.DEP_MARCAJ); alt pachet nou = alt text = o noua verificare
MARCAJ = 'pypdf, Pillow, extract-msg, Tesseract eng'
LACATE = []


def amprenta(cale):
    with open(cale, 'rb') as h:
        return hashlib.md5(h.read()).hexdigest()


def dubluri(fisiere, dosar):
    """Numele de sters: din fiecare grup cu acelasi continut ramane unul singur, de preferat cel fara sufix de copie
    (_<6 hex> pus de ServiceNow, " (2)" pus la descarcare), apoi primul dupa nume."""
    grupe = {}
    for f in fisiere:
        grupe.setdefault(amprenta(os.path.join(dosar, f)), []).append(f)
    sterse = set()
    for g in grupe.values():
        if len(g) > 1:
            pastrat = min(g, key=lambda f: (bool(re.search(r'(_[0-9a-fA-F]{6}| \(\d+\))\.\w+$', f)), f.lower()))
            sterse |= {f for f in g if f != pastrat}
    return sterse


def aprobari_din_email(msg, dest, note):
    """RBGA-*.pdf atasate in emailul .msg -> dest; intoarce caile scrise."""
    gasite = []
    try:
        import extract_msg
        mesaj = extract_msg.Message(msg)            # pastrat cat se citesc atasamentele
        try:
            for at in mesaj.attachments:
                nume = os.path.basename(at.longFilename or at.shortFilename or '')
                if nume.lower().startswith('rbga') and nume.lower().endswith('.pdf') and isinstance(at.data, bytes):
                    cale = os.path.join(dest, nume)
                    with open(cale, 'wb') as h:
                        h.write(at.data)
                    gasite.append(cale)
        finally:
            mesaj.close()
    except Exception as e:                          # email stricat sau biblioteca lipsa: binder-ul merge mai departe
        note.append('email necitit %s (%s)' % (os.path.basename(msg), type(e).__name__))
    return sorted(gasite, key=lambda c: os.path.basename(c).lower())


def ale_robotului(fisiere, tichet):
    """v3.79: fisierele puse de robot pe tichet la o inchidere de dinainte: binder-ul final <nr>_<tichet>.pdf si factura
    <nr>.pdf a aceluiasi <nr>. Fara tichet nu se scoate nimic (un PDF cu nume de numar poate fi un PO)."""
    if not tichet:
        return set()
    finale = {}
    for f in fisiere:
        m = re.match(r'^(\d{4,})_' + re.escape(tichet) + r'(?: \(\d+\))?\.pdf$', f, re.I)
        if m:
            finale[f] = m.group(1)
    numere = set(finale.values())
    facturi = {f for f in fisiere if re.match(r'^(\d{4,})(?: \(\d+\))?\.pdf$', f, re.I)
               and re.match(r'^(\d{4,})', f).group(1) in numere}
    return set(finale) | facturi


def tichet_din_tinta(tinta):
    """Numarul tichetului din numele dosarului tinta (<numar> <titlu>); '' daca nu incepe cu un numar de tichet."""
    m = re.match(r'^([A-Za-z]{2,}\d{5,})\b', os.path.basename(os.path.normpath(tinta or '')))
    return m.group(1) if m else ''


def ordine(lucru, note, tichet=''):
    """Caile PDF in ordinea din binder."""
    atas = os.path.join(lucru, 'atasamente')
    exp = os.path.join(lucru, 'pdf')
    fisiere = sorted(os.listdir(atas), key=str.lower)
    if not fisiere:
        raise ValueError('niciun atasament in ' + atas)
    robot = ale_robotului(fisiere, tichet)
    if robot:
        note.append('fisierele robotului de la o inchidere anterioara nu intra: ' + ', '.join(sorted(robot)))
        fisiere = [f for f in fisiere if f not in robot]
        if not fisiere:
            raise ValueError('niciun atasament in afara fisierelor robotului in ' + atas)
    sterse = dubluri(fisiere, atas)
    if sterse:
        note.append('dublura stearsa: ' + ', '.join(sorted(sterse)))
    fisiere = [f for f in fisiere if f not in sterse]

    def export(f):
        cale = os.path.join(exp, os.path.splitext(f)[0] + '.pdf')
        if os.path.exists(cale):
            return [cale]
        note.append('fara PDF din Excel: ' + f)
        return []

    excel = [f for f in fisiere if f.lower().endswith(EXCEL)]
    form_marcate = set()
    marcaj = os.path.join(lucru, 'formular.txt')
    if os.path.exists(marcaj):
        form_marcate = {l.strip().lower() for l in open(marcaj, encoding='utf-8-sig') if l.strip()}
    form = [f for f in excel if FORMULAR in f.lower() or f.lower() in form_marcate]
    chk = [f for f in excel if f not in form and CHECKLIST in f.lower()]
    mu = [f for f in excel if f not in form + chk and f.lower().startswith(MARKUP)]
    alte_excel = [f for f in excel if f not in form + chk + mu]
    pdfuri = [f for f in fisiere if f.lower().endswith('.pdf')]
    rbga = [f for f in pdfuri if f.lower().startswith('rbga')]
    alte_pdf = [f for f in pdfuri if f not in rbga]
    emailuri = [f for f in fisiere if f.lower().endswith('.msg')]
    restul = [f for f in fisiere if f not in excel + pdfuri + emailuri]

    aprobari = [os.path.join(atas, f) for f in rbga]
    if not aprobari:
        dest = os.path.join(lucru, 'din_email')
        os.makedirs(dest, exist_ok=True)
        for m in emailuri:
            aprobari += aprobari_din_email(os.path.join(atas, m), dest, note)
        if not aprobari:
            note.append('fara aprobare RBGA')
    if restul:
        note.append('nu intra in binder: ' + ', '.join(restul))

    cerere = os.path.join(lucru, 'cerere_principala.pdf')
    cai = [cerere] if os.path.isfile(cerere) else []
    for f in form + chk:
        cai += export(f)
    cai += sorted(aprobari, key=lambda c: os.path.basename(c).lower()) + [os.path.join(atas, f) for f in alte_pdf]
    for f in mu + alte_excel:
        cai += export(f)
    unice, vazute = [], set()                       # aceeasi aprobare din doua emailuri: o singura data
    for c in cai:
        a = amprenta(c)
        if a not in vazute:
            vazute.add(a)
            unice.append(c)
    return unice


def scrie(w, dest):
    nou = None
    try:
        with tempfile.NamedTemporaryFile(dir=os.path.dirname(os.path.abspath(dest)), suffix='.nou', delete=False) as h:
            nou = h.name
            w.write(h)
        os.replace(nou, dest)
    finally:
        if nou is not None and os.path.exists(nou):
            os.remove(nou)


def mod_verifica(cale, numar):
    from pypdf import PdfReader
    if not numar.strip():
        return False
    text = ' '.join((pg.extract_text() or '') for pg in PdfReader(cale).pages)
    return re.search(r'(?<!\d)' + re.escape(numar.strip()) + r'(?!\d)', text) is not None


def mod_final(binder, pagina, dest):
    from pypdf import PdfReader, PdfWriter
    noi, vechi = PdfReader(pagina).pages, PdfReader(binder).pages
    w = PdfWriter()
    for pg in list(noi) + list(vechi)[len(noi):]:
        w.add_page(pg)
    scrie(w, dest)
    if os.path.normcase(os.path.abspath(os.path.dirname(binder))) == os.path.normcase(os.path.abspath(os.path.dirname(dest))) \
            and os.path.normcase(os.path.abspath(binder)) != os.path.normcase(os.path.abspath(dest)):
        os.remove(binder)
    return len(w.pages)


def mod_uneste(dest, cai):
    from pypdf import PdfReader, PdfWriter
    w = PdfWriter()
    for c in cai:
        pagini = PdfReader(c).pages
        if not len(pagini):
            raise ValueError('PDF fara pagini: ' + os.path.basename(c))
        for pg in pagini:
            w.add_page(pg)
    scrie(w, dest)
    return len(w.pages)


def mod_mediu():
    """v3.79: 0 = pypdf se poate folosi (binder, factura EP1); 3 = lipseste. extract-msg lipsa e doar o nota."""
    try:
        import pypdf  # noqa: F401
    except Exception as e:
        marcheaza_dependinte(False)
        print('EROARE\tpypdf: %s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' ')))
        return 3
    try:
        import extract_msg  # noqa: F401
        nota = ''
    except Exception:
        marcheaza_dependinte(False)
        nota = 'extract-msg lipseste (aprobarea din email nu se poate scoate)'
    print('OK\t' + nota)
    return 0


def camp_ocr(text, eticheta, nume, format_valoare=None):
    valori = re.findall(r'^[ \t]*(?:' + eticheta + r')[ \t]*:?[ \t]*([^\r\n]*)$', text, flags=re.I | re.M)
    if len(valori) != 1:
        raise ValueError('OCR: nu am identificat un singur camp ' + nume)
    valoare = ' '.join(valori[0].split()).strip(' |_')
    if format_valoare is not None and not re.fullmatch(format_valoare, valoare):
        raise ValueError('OCR: valoare neclara la ' + nume)
    return valoare


def campuri_cerere_ep1(text):
    text = text.replace('\r\n', '\n').replace('\r', '\n')    # v3.94: Tesseract pe Windows poate scrie CRLF
    if not re.search(r'^[ \t]*Invoice Request Form[ \t]*$', text, flags=re.I | re.M):
        raise ValueError('OCR: PDF-ul nu are titlul Invoice Request Form')
    if re.search(r'^Invoice\s+Number\s*:?[^\r\n]*[0-9]{6,}', text, flags=re.I | re.M):
        raise ValueError('OCR: formularul are deja un Invoice Number')
    client = camp_ocr(text, r'Account Number\s*:?\s*(?:\(if app\.\))?', 'Account Number', r'[0-9]{8}')
    cont = camp_ocr(text, 'General Ledger Code', 'General Ledger Code', r'[0-9]{10}')
    centru = camp_ocr(text, 'Cost Centre', 'Cost Centre', r'(?:[0-9]{6})?')
    contact = camp_ocr(text, r'Contact Name\s*/\s*Reference No', 'Contact Name/Reference No')
    sectiuni = re.split(r'^\s*Text\s*/\s*description\s+to\s+be\s+entered\s+on\b', text, flags=re.I | re.M)
    if len(sectiuni) != 2:
        raise ValueError('OCR: lipseste sectiunea Text/description')
    corp = re.split(r'^[ \t]*(?:Please\s*tick|Any other details)', sectiuni[1], maxsplit=1, flags=re.I | re.M)[0]
    descriere = ' '.join(re.sub(r'\binvoice\s*:', '', corp, flags=re.I).split()).strip(' |_')
    if not descriere:
        raise ValueError('OCR: Text/description e gol')

    simboluri = {'\u00a3': 'GBP', '\u20ac': 'EUR', '$': 'USD'}
    monede = set()
    sume = []
    for eticheta in ('Net', 'VAT', 'Gross'):
        brut = camp_ocr(sectiuni[0], eticheta, eticheta)
        potrivire = re.fullmatch(r'(?:(GBP|EUR|USD|[\u00a3\u20ac$])\s*)?([0-9]+(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)', brut)
        if potrivire is None:
            raise ValueError('OCR: suma neclara la ' + eticheta)
        simbol, numar = potrivire.groups()
        if simbol:
            monede.add(simboluri.get(simbol, simbol))
        sume.append(Decimal(numar.replace(',', '')))
    suma_antet = camp_ocr(sectiuni[0], 'Amount', 'Amount')
    antet = re.match(r'^(GBP|EUR|USD|[\u00a3\u20ac$])', suma_antet)
    if antet:
        simbol = antet[1]
        monede.add(simboluri.get(simbol, simbol))
    if len(monede) != 1:
        raise ValueError('OCR: moneda lipseste sau difera intre sume')
    net, tva, total = sume
    if not (net > 0 and net + tva == total):
        raise ValueError('OCR: Net + VAT trebuie sa dea Gross, cu Net pozitiv')
    return (client, cont, centru, monede.pop(), *(format(s, '.2f') for s in sume), contact, descriere)


def png_din_flate(latime, inaltime, biti, culori, date):
    """v3.93: un flux Flate cu predictor PNG (Predictor >= 10) dintr-un PDF este chiar IDAT-ul unui PNG.
    Cu antetul PNG pus in fata, Pillow il decodeaza in C (pypdf aplica predictorul rand cu rand, in Python: minute)."""
    def bucata(nume, continut):
        return struct.pack('>I', len(continut)) + nume + continut + struct.pack('>I', zlib.crc32(nume + continut))
    antet = struct.pack('>IIBBBBB', latime, inaltime, biti, 0 if culori == 1 else 2, 0, 0, 0)
    return b'\x89PNG\r\n\x1a\n' + bucata(b'IHDR', antet) + bucata(b'IDAT', date) + bucata(b'IEND', b'')


def unul(valoare):
    """/Filter si /DecodeParms pot fi si liste cu un singur element."""
    if isinstance(valoare, list):
        return valoare[0] if len(valoare) == 1 else None
    return valoare


def imagine_rapida(obiect):
    """v3.93: imaginea Flate + predictor PNG, gri sau RGB, fara /Decode, ca PNG pentru Pillow; None = alt fel."""
    from PIL import Image

    filtru, parametri = unul(obiect.get('/Filter')), unul(obiect.get('/DecodeParms'))
    if filtru != '/FlateDecode' or parametri is None or '/Decode' in obiect:
        return None
    parametri = parametri.get_object()
    spatiu = obiect.get('/ColorSpace')
    spatiu = spatiu.get_object() if spatiu is not None else None
    if isinstance(spatiu, list) and len(spatiu) == 2 and spatiu[0] == '/ICCBased':
        culori = int(spatiu[1].get_object().get('/N', 0))
    else:
        culori = {'/DeviceGray': 1, '/DeviceRGB': 3}.get(spatiu, 0)
    latime, inaltime, biti = int(obiect['/Width']), int(obiect['/Height']), int(obiect.get('/BitsPerComponent', 8))
    if (int(parametri.get('/Predictor', 1)) < 10 or int(parametri.get('/Colors', 1)) != culori
            or int(parametri.get('/BitsPerComponent', 8)) != biti or int(parametri.get('/Columns', 1)) != latime
            or (culori, biti) not in ((1, 1), (1, 8), (3, 8))):
        return None
    imagine = Image.open(BytesIO(png_din_flate(latime, inaltime, biti, culori, obiect._data)))
    imagine.load()
    return imagine


def imagine_scan(pagina):
    """v3.93: imaginea scanata a paginii; Flate + predictor PNG pe drumul rapid, restul prin pypdf."""
    try:
        xobiecte = pagina['/Resources']['/XObject']
        imagini = [x.get_object() for x in xobiecte.values() if x.get_object().get('/Subtype') == '/Image']
        if len(imagini) == 1:
            imagine = imagine_rapida(imagini[0])
            if imagine is not None:
                return imagine
    except Exception:
        pass
    return pagina.images[0].image


def pregateste_ocr(imagine, rotatie=0, latura=LATURA_OCR):
    """v3.93: rotita ca pagina, micsorata daca e mai mare decat ~300 dpi pe A4 (Tesseract ar lucra de cateva ori mai
    mult), in modurile pe care PNG le stie. -> octetii PNG pentru Tesseract."""
    if rotatie:
        imagine = imagine.rotate(-rotatie, expand=True)
    if imagine.mode not in ('1', 'L', 'RGB'):
        imagine = imagine.convert('RGB')
    if max(imagine.size) > latura:
        imagine = imagine.convert('L' if imagine.mode == '1' else imagine.mode)
        imagine.thumbnail((latura, latura))
    iesire = BytesIO()
    imagine.save(iesire, format='PNG', compress_level=1)
    return iesire.getvalue(), imagine.size


def ruleaza(comanda, timeout, intrare=None, env=None):
    """v3.93: ca subprocess.run(capture_output=True, timeout=...), fara fereastra; procesul e tinut in COPII, ca ceasul
    (paznic) sa-l poata opri: Tesseract, pip, PowerShell, instalatorul."""
    proces = subprocess.Popen(comanda, stdin=subprocess.DEVNULL if intrare is None else subprocess.PIPE,
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, creationflags=FARA_FEREASTRA)
    COPII.append(proces)
    try:
        iesire, erori = proces.communicate(intrare, timeout=timeout)
    except subprocess.TimeoutExpired:
        proces.kill()
        proces.communicate()
        raise
    finally:
        COPII.remove(proces)
    return subprocess.CompletedProcess(comanda, proces.returncode, iesire, erori)


def ruleaza_copil(comanda, intrare, timeout):
    try:
        r = ruleaza(comanda, timeout, intrare)
    except subprocess.TimeoutExpired:
        raise ValueError('OCR: Tesseract nu a terminat in %d s' % timeout) from None
    return r.returncode, r.stdout


def citeste_cerere_ep1(cale, progres=lambda text: None):
    from pypdf import PdfReader

    executabil = cauta_tesseract()
    if not executabil:
        marcheaza_dependinte(False)
        raise ValueError('OCR: lipseste Tesseract cu limba engleza (PORNESTE il instaleaza; vezi GHID).')
    try:
        import PIL  # noqa: F401
    except ImportError as e:
        marcheaza_dependinte(False)
        raise ValueError('OCR: lipseste Pillow in Python-ul robotului (PORNESTE il instaleaza; vezi GHID).') from e
    progres('deschid PDF-ul')
    pagini = PdfReader(cale).pages
    if not len(pagini) or len(pagini[0].images) != 1:
        raise ValueError('OCR: prima pagina trebuie sa fie o singura imagine scanata')
    progres('extrag imaginea scanata')
    imagine = imagine_scan(pagini[0])
    progres('pregatesc imaginea (%dx%d px)' % imagine.size)
    intrare, marime = pregateste_ocr(imagine, pagini[0].rotation)
    progres('Tesseract citeste scanul (%dx%d px)' % marime)
    cod, iesire = ruleaza_copil([executabil, 'stdin', 'stdout', '-l', 'eng', '--psm', '4'], intrare, TESSERACT_SEC)
    if cod:
        marcheaza_dependinte(False)                     # poate lipseste limba engleza: PORNESTE verifica din nou
        raise ValueError('OCR: Tesseract nu a putut citi scanul in engleza')
    progres('verific campurile')
    return campuri_cerere_ep1(iesire.decode('utf-8', 'replace'))


def paznic(rezultat, limita, mesaj, jurnal=lambda text: None):
    """v3.93: pentru un mod pornit de Excel fara asteptare. Scrie <rezultat>.pid; progres(text) -> <rezultat>.stare
    (etapa pe care Excel o arata pe Panou); termina(rand) scrie rezultatul o singura data (atomic). Dupa limita secunde
    opreste copiii (Tesseract, pip, instalatorul), scrie EROARE cu mesaj % (limita, etapa) si iese. -> (progres, termina, ceas)"""
    etapa = ['pornesc']
    scris = threading.Lock()

    def progres(text):
        etapa[0] = text
        jurnal(text)
        try:
            scrie_atomic(rezultat + '.stare', text)
        except OSError:
            pass

    def termina(rand):
        if scris.acquire(blocking=False):
            jurnal('rezultat: ' + (rand[0] if rand[0] == 'OK' else ' | '.join(rand)))   # fara campurile formularului
            scrie_atomic(rezultat, '\t'.join(rand))
            return True
        return False

    def prea_lung():
        for proces in list(COPII):
            try:
                proces.kill()
            except OSError:
                pass
        for lacat in list(LACATE):
            try:
                os.remove(lacat)
            except OSError:
                pass
        try:
            termina(('EROARE', mesaj % (limita, etapa[0])))
        finally:
            os._exit(1)

    try:
        scrie_atomic(rezultat + '.pid', str(os.getpid()))
    except OSError:
        pass
    ceas = threading.Timer(limita, prea_lung)
    ceas.daemon = True
    ceas.start()
    return progres, termina, ceas


def mod_ocr_ep1(cale, rezultat, limita=LIMITA_OCR):
    """Scrie <rezultat> (atomic) la sfarsit; v3.93: <rezultat>.pid si <rezultat>.stare (etapa) cat lucreaza, iar dupa
    limita secunde se opreste singur, cu etapa la care a ramas (Excel nu mai asteapta la nesfarsit)."""
    jurnal_instalare('pornesc OCR (Python %s)' % sys.version.split()[0], 'ocr.log')
    progres, termina, ceas = paznic(rezultat, limita, 'OCR: nu a terminat in %d s (ramas la: %s)',
                                    lambda text: jurnal_instalare(text, 'ocr.log'))
    try:
        rand = ('OK', *citeste_cerere_ep1(cale, progres))
    except Exception as e:
        rand = ('EROARE', ' '.join(str(e).split()))
    ceas.cancel()
    if not termina(rand):
        time.sleep(5)                                   # ceasul tocmai scrie EROARE si opreste procesul
    return 0 if rand[0] == 'OK' else 1


def candidati_tesseract(mediu):
    """v3.92: tesseract.exe in Program Files sau instalat doar pentru utilizator (LOCALAPPDATA)."""
    baze = [mediu.get(cheie) for cheie in ('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432')]
    local = mediu.get('LOCALAPPDATA')
    if local:
        baze += [ntpath.join(local, 'Programs'), local]
    cai = []
    for baza in baze:
        cale = ntpath.join(baza, 'Tesseract-OCR', 'tesseract.exe') if baza else ''
        if cale and cale not in cai:
            cai.append(cale)
    return cai


def dosar_tesseract(locatie, dezinstalare):
    """v3.92: dosarul lui Tesseract din registru: InstallLocation sau dosarul lui UninstallString; '' daca nu e."""
    loc = (locatie or '').strip().strip('"').rstrip('\\')
    if loc:
        return loc
    text = (dezinstalare or '').strip()
    gasit = re.match(r'"([^"]+)"', text) or re.match(r'(.+?\.exe)(?:\s|$)', text, flags=re.I)
    return ntpath.dirname(gasit.group(1)) if gasit else ''


def tesseract_din_registru():
    """v3.92: tesseract.exe din cheia de dezinstalare a lui Tesseract-OCR (HKCU si HKLM, 64 si 32 de biti)."""
    try:
        import winreg
    except ImportError:
        return []
    cai = []
    for radacina in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for vedere in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
            valori = []
            try:
                with winreg.OpenKey(radacina, TESSERACT_CHEIE, 0, winreg.KEY_READ | vedere) as cheie:
                    for nume in ('InstallLocation', 'UninstallString'):
                        try:
                            valori.append(str(winreg.QueryValueEx(cheie, nume)[0]))
                        except OSError:
                            valori.append('')
            except OSError:
                continue
            dosar = dosar_tesseract(*valori)
            if dosar:
                cai.append(ntpath.join(dosar, 'tesseract.exe'))
    return cai


def cauta_tesseract():
    """Tesseract din PATH; pe Windows si din registru sau din dosarele obisnuite (v3.92: si LOCALAPPDATA). None = lipseste."""
    gasit = shutil.which('tesseract')
    if gasit or os.name != 'nt':
        return gasit
    for cale in tesseract_din_registru() + candidati_tesseract(os.environ):
        if os.path.isfile(cale):
            return cale
    return None


def limbi_tesseract(executabil):
    r = ruleaza([executabil, '--list-langs'], 20)
    text = (r.stdout + b'\n' + r.stderr).decode('utf-8', 'replace')
    return {linie.strip() for linie in text.splitlines() if linie.strip()}


def lipsuri(progres=lambda text: None):
    """v3.92: ce lipseste: pachetele pip (cu numele de instalare) si 'Tesseract' (lipsa sau fara limba engleza)."""
    progres('verific pachetele Python: pypdf, Pillow, extract-msg...')
    importlib.invalidate_caches()
    lipsa = [pachet for pachet, modul in PACHETE if importlib.util.find_spec(modul) is None]
    progres('verific Tesseract OCR (cu limba engleza)...')
    try:
        executabil = cauta_tesseract()
        if not executabil or 'eng' not in limbi_tesseract(executabil):
            lipsa.append('Tesseract')
    except Exception:
        lipsa.append('Tesseract')
    return lipsa


def text_eroare(e):
    if isinstance(e, subprocess.TimeoutExpired):
        return 'nu a terminat in %d s' % e.timeout
    return ' '.join(str(e).split()) or type(e).__name__


def proxy_din_raspuns(text, url):
    """v3.92: raspunsul lui GetSystemWebProxy().GetProxy(url): adresa proxy-ului, '' = direct, None = necunoscut."""
    linii = [linie.strip() for linie in (text or '').splitlines() if linie.strip()]
    if not linii:
        return None
    gazda = urllib.parse.urlsplit(linii[-1]).hostname
    if not gazda:
        return None
    if gazda.lower() == (urllib.parse.urlsplit(url).hostname or '').lower():
        return ''
    return linii[-1].rstrip('/')


def proxy_pentru(url):
    """v3.92: proxy-ul pentru url: HTTPS_PROXY, apoi setarea Windows (si scriptul PAC, prin PowerShell), apoi registrul."""
    for cheie in ('HTTPS_PROXY', 'https_proxy'):
        if os.environ.get(cheie):
            return os.environ[cheie]
    if os.name == 'nt':
        comanda = "[System.Net.WebRequest]::GetSystemWebProxy().GetProxy('%s').AbsoluteUri" % url
        try:
            r = ruleaza(['powershell', '-NoProfile', '-NonInteractive', '-Command', comanda], 30)
            gasit = proxy_din_raspuns(r.stdout.decode('utf-8', 'replace'), url)
            if gasit is not None:
                return gasit
        except Exception:
            pass
    return urllib.request.getproxies().get('https', '')


def comanda_pip(pachet, proxy, venv=None):
    """v3.92: pip in Python-ul robotului, fara administrator (--user, in afara unui venv), prin proxy daca e."""
    if venv is None:
        venv = sys.prefix != getattr(sys, 'base_prefix', sys.prefix)
    comanda = [sys.executable, '-m', 'pip', 'install', '--disable-pip-version-check', '--no-input',
               '--no-warn-script-location', '--prefer-binary', '--timeout', '20', '--retries', '1']
    if not venv:
        comanda.append('--user')
    if proxy:
        comanda += ['--proxy', proxy]
    return comanda + [pachet]


def motiv_pip(text):
    """v3.92: motivul scurt al unei instalari pip nereusite."""
    if re.search(r'\b407\b|Proxy Authentication Required', text or '', flags=re.I):
        return 'proxy-ul firmei cere autentificare (407)'
    linii = [' '.join(linie.split()) for linie in (text or '').splitlines() if linie.strip()]
    erori = [linie for linie in linii if linie.upper().startswith('ERROR')]
    return ((erori or linii or ['pip nu a spus de ce'])[-1])[:200]


def instaleaza_pachet(pachet, proxy):
    r = ruleaza(comanda_pip(pachet, proxy), 180)
    if r.returncode:
        raise ValueError(motiv_pip((r.stdout + b'\n' + r.stderr).decode('utf-8', 'replace')))
    proba = ruleaza([sys.executable, '-c', 'import ' + dict(PACHETE)[pachet]], 60)
    if proba.returncode:
        raise ValueError('instalat, dar Python nu il poate incarca')


def deschizator(proxy):
    """v3.92: proxy '' = direct, None = setarea implicita (variabilele de mediu / registrul)."""
    manere = [] if proxy is None else [urllib.request.ProxyHandler({'http': proxy, 'https': proxy} if proxy else {})]
    return urllib.request.build_opener(*manere)


def descarca(url, dest, sha256, proxy, progres, limita=240):
    """v3.92: url -> dest, cu suma SHA-256 verificata (altfel ValueError)."""
    suma = hashlib.sha256()
    inceput = time.monotonic()
    primit = urmator = 0
    with deschizator(proxy).open(url, timeout=30) as raspuns, open(dest, 'wb') as f:
        total = int(raspuns.headers.get('Content-Length') or 0)
        while True:
            bucata = raspuns.read(1 << 16)
            if not bucata:
                break
            f.write(bucata)
            suma.update(bucata)
            primit += len(bucata)
            if time.monotonic() - inceput > limita:
                raise ValueError('descarcarea dureaza peste %d s' % limita)
            if primit >= urmator:
                progres('descarc Tesseract OCR: %d din %d MB...' % (primit >> 20, total >> 20))
                urmator = primit + (2 << 20)
    if suma.hexdigest() != sha256.lower():
        raise ValueError('instalatorul descarcat nu are suma SHA-256 asteptata (nu l-am pornit)')


def comanda_tesseract(instalator, dosar):
    """v3.92: instalatorul NSIS fara ferestre (/S); /D= sta ultimul si fara ghilimele, si cand calea are spatii."""
    return '"%s" /S /D=%s' % (instalator, dosar)


def instaleaza_tesseract(proxy, progres):
    """v3.92: Tesseract (cu limba engleza) in LOCALAPPDATA\\Programs\\Tesseract-OCR, doar pentru utilizator.
    RunAsInvoker: instalatorul nu cere drepturi de administrator (fara fereastra UAC)."""
    local = os.environ.get('LOCALAPPDATA')
    if os.name != 'nt' or not local:
        raise ValueError('se instaleaza automat doar pe Windows')
    dosar = ntpath.join(local, 'Programs', 'Tesseract-OCR')
    lucru = tempfile.mkdtemp(prefix='RobotSAP_tesseract_')
    try:
        instalator = os.path.join(lucru, 'tesseract-ocr-w64-setup.exe')
        progres('descarc Tesseract OCR de pe github.com...')
        descarca(TESSERACT_URL, instalator, TESSERACT_SHA256, proxy, progres)
        progres('instalez Tesseract OCR pentru utilizatorul tau (fara administrator)...')
        mediu = dict(os.environ, __COMPAT_LAYER='RunAsInvoker')
        r = ruleaza(comanda_tesseract(instalator, dosar), 240, env=mediu)
        if r.returncode:
            raise ValueError('instalatorul s-a oprit cu codul %d' % r.returncode)
    finally:
        shutil.rmtree(lucru, ignore_errors=True)
    progres('verific Tesseract OCR instalat...')
    for _ in range(30):
        executabil = cauta_tesseract()
        if executabil:
            if 'eng' not in limbi_tesseract(executabil):
                raise ValueError('instalat fara limba engleza')
            return
        time.sleep(1)
    raise ValueError('instalatorul a terminat, dar nu gasesc tesseract.exe in ' + dosar)


def ia_lacat(cale, vechime=900):
    """v3.92: o singura instalare odata (alt PORNESTE cat ruleaza prima). v3.93: un lacat mai vechi de 15 minute e
    uitat (instalarea se opreste singura dupa LIMITA_DEPENDINTE)."""
    try:
        if time.time() - os.path.getmtime(cale) > vechime:
            os.remove(cale)
    except OSError:
        pass
    try:
        os.close(os.open(cale, os.O_CREAT | os.O_EXCL | os.O_WRONLY))
        return True
    except FileExistsError:
        return False


def scrie_atomic(cale, text):
    with open(cale + '.nou', 'w', encoding='utf-8') as f:
        f.write(text)
    os.replace(cale + '.nou', cale)


def dosar_robot():
    """v3.93: %LOCALAPPDATA%\\RobotSAP (acolo pune Excel scriptul); None fara LOCALAPPDATA (nu e Windows)."""
    local = os.environ.get('LOCALAPPDATA')
    return os.path.join(local, 'RobotSAP') if local else None


def jurnal_instalare(text, nume='instalare.log'):
    """v3.93: o linie in %LOCALAPPDATA%\\RobotSAP\\instalare.log (v3.94: si ocr.log, etapele OCR-ului, fara campuri);
    ramane si daca Excel e oprit din Task Manager."""
    dosar = dosar_robot()
    if not dosar:
        return
    cale = os.path.join(dosar, nume)
    try:
        os.makedirs(dosar, exist_ok=True)
        if os.path.getsize(cale) > 1 << 20:
            os.replace(cale, cale + '.vechi')
    except OSError:
        pass
    try:
        with open(cale, 'a', encoding='utf-8') as f:
            f.write('%s  [%d]  %s\n' % (time.strftime('%Y-%m-%d %H:%M:%S'), os.getpid(), ' '.join(str(text).split())))
    except OSError:
        pass


def marcheaza_dependinte(gata):
    """v3.93: dependinte.ok = totul e instalat pe calculatorul asta, iar Excel nu mai porneste verificarea la
    deschiderile urmatoare. Cand OCR-ul sau binder-ul gasesc ceva lipsa, il sterg: urmatorul PORNESTE verifica din nou."""
    dosar = dosar_robot()
    if not dosar:
        return
    cale = os.path.join(dosar, 'dependinte.ok')
    try:
        if gata:
            os.makedirs(dosar, exist_ok=True)
            scrie_atomic(cale, 'OK\t%s\t%s\n' % (MARCAJ, time.strftime('%Y-%m-%d %H:%M:%S')))
        elif os.path.exists(cale):
            os.remove(cale)
            jurnal_instalare('lipseste ceva: am sters dependinte.ok, urmatorul PORNESTE verifica din nou')
    except OSError:
        pass


def instaleaza_lipsuri(lipsa, progres, lacat=None, asteptare=0):
    """v3.92: pune pachetele si Tesseract care lipsesc -> (instalate, motive). Un esec nu le opreste pe celelalte.
    v3.93: o instalare pornita mai devreme (alt Excel, o rulare oprita) e asteptata cel mult asteptare secunde, apoi
    se verifica din nou ce mai lipseste."""
    instalate, motive = [], []
    lacat = lacat or os.path.join(os.path.dirname(os.path.abspath(__file__)), 'instalare.lacat')
    inceput = time.monotonic()
    asteptat = False
    while not ia_lacat(lacat):
        if time.monotonic() - inceput >= asteptare:
            return instalate, ['o instalare pornita mai devreme inca ruleaza']
        progres('astept instalarea pornita mai devreme (inca lucreaza)...')
        asteptat = True
        time.sleep(3)
    LACATE.append(lacat)
    try:
        if asteptat:
            lipsa = lipsuri(progres)                    # cea dinainte poate sa fi pus deja ce lipsea
        pachete = [pachet for pachet, _ in PACHETE if pachet in lipsa]
        proxy = None
        if pachete:
            progres('caut proxy-ul Windows pentru pypi.org...')
            proxy = proxy_pentru(PYPI)
            progres('verific legatura la pypi.org%s...' % (' prin proxy' if proxy else ''))
            try:                                    # fara legatura, pip ar astepta pentru fiecare pachet
                deschizator(proxy).open(PYPI, timeout=15).close()
            except Exception as e:
                motive.append('pip: nu ajung la pypi.org%s (%s)' % (' prin ' + proxy if proxy else '', text_eroare(e)))
                pachete = []
        for pachet in pachete:
            progres('instalez %s (pip --user)...' % pachet)
            try:
                instaleaza_pachet(pachet, proxy)
                instalate.append(pachet)
            except Exception as e:
                motive.append('%s: %s' % (pachet, text_eroare(e)))
        if 'Tesseract' in lipsa:
            progres('caut proxy-ul Windows pentru github.com...')
            try:
                instaleaza_tesseract(proxy_pentru(TESSERACT_URL), progres)
                instalate.append('Tesseract')
            except Exception as e:
                motive.append('Tesseract: ' + text_eroare(e))
    finally:
        LACATE.remove(lacat)
        try:
            os.remove(lacat)
        except OSError:
            pass
    if asteptat:                                    # instalate de cea dinainte: nu mai lipsesc
        instalate += [nume for nume in [pachet for pachet, _ in PACHETE] + ['Tesseract'] if nume not in lipsa]
    return instalate, motive


def mod_dependinte(rezultat, instaleaza, limita=LIMITA_DEPENDINTE):
    """v3.92: OK<TAB><instalate acum>  sau  LIPSA<TAB><ce lipseste><TAB><motive>  sau  EROARE<TAB><mesaj>, iesire 0 / 1.
    <rezultat>.stare = ce face acum (Panoul il arata cat asteapta). v3.93: pornit de Excel in fundal; fiecare etapa
    intra si in instalare.log, iar dupa limita secunde se opreste singur. Totul gata -> dependinte.ok."""
    jurnal_instalare('pornesc %s (Python %s)' % ('verificarea si instalarea' if instaleaza else 'verificarea',
                                                 sys.version.split()[0]))
    progres, termina, ceas = paznic(rezultat, limita, 'instalarea automata nu a terminat in %d s (ramas la: %s)',
                                    jurnal_instalare)
    try:
        lipsa = lipsuri(progres)
        if lipsa:
            jurnal_instalare('lipsesc: ' + ', '.join(lipsa))
        instalate, motive = instaleaza_lipsuri(lipsa, progres, asteptare=300) if lipsa and instaleaza else ([], [])
        ramase = [nume for nume in lipsa if nume not in instalate]
        if instalate:
            jurnal_instalare('instalat: ' + ', '.join(instalate))
        if ramase:
            rand = ('LIPSA', ', '.join(ramase), '; '.join(motive))
        else:
            rand = ('OK', ', '.join(nume for nume in instalate if nume in lipsa))
    except Exception as e:
        rand = ('EROARE', text_eroare(e))
    ceas.cancel()
    marcheaza_dependinte(rand[0] == 'OK')
    if not termina(rand):
        time.sleep(5)                                   # ceasul tocmai scrie EROARE si opreste procesul
    return 0 if rand[0] == 'OK' else 1


def moduri(argv):
    """verifica / final / uneste / mediu; None daca argv nu e unul dintre ele (modul binder)."""
    if len(argv) < 2 or argv[1] not in ('verifica', 'final', 'uneste', 'mediu'):
        return None
    m = argv[1]
    if m == 'mediu':
        return mod_mediu()
    if (m == 'verifica' and len(argv) != 4) or (m == 'final' and len(argv) != 5) or (m == 'uneste' and len(argv) < 4):
        print(__doc__)
        return 2
    try:
        if m == 'verifica':
            gasit = mod_verifica(argv[2], argv[3])
            print('OK' if gasit else 'NU')
            return 0 if gasit else 1
        if m == 'final':
            print('OK\t%s\t%d' % (argv[4], mod_final(argv[2], argv[3], argv[4])))
        else:
            print('OK\t%s\t%d' % (argv[2], mod_uneste(argv[2], argv[3:])))
        return 0
    except Exception as e:
        print('EROARE\t%s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' ')))
        return 2 if m == 'verifica' else 1


def main(argv):
    if len(argv) == 4 and argv[1] == 'ocr_ep1':
        return mod_ocr_ep1(argv[2], argv[3])
    if len(argv) in (3, 4) and argv[1] == 'dependinte':
        return mod_dependinte(argv[2], argv[3:] == ['instaleaza'])
    cod = moduri(argv)
    if cod is not None:
        return cod
    if len(argv) != 3:
        print(__doc__)
        return 2
    lucru, tinta = argv[1], argv[2]
    rezultat = os.path.join(lucru, 'rezultat.txt')
    try:
        from pypdf import PdfReader, PdfWriter
        note = []
        cai = ordine(lucru, note, tichet_din_tinta(tinta))
        if not cai:
            raise ValueError('nimic de pus in binder (niciun PDF si niciun Excel tiparit)')
        w = PdfWriter()
        for c in cai:
            for pg in PdfReader(c).pages:
                w.add_page(pg)
        os.makedirs(tinta, exist_ok=True)           # alte fisiere din dosar (binder-ul final, ale tale) raman
        binder = os.path.join(tinta, 'Binder1.pdf')
        nou = binder + '.nou'
        with open(nou, 'wb') as h:
            w.write(h)
        os.replace(nou, binder)
        linie = 'OK\t%s\t%d\t%s' % (binder, len(w.pages), '; '.join(note))
        cod = 0
    except Exception as e:
        linie = 'EROARE\t%s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' '))
        cod = 1
    with open(rezultat, 'w', encoding='utf-8') as h:
        h.write(linie)
    print(linie)
    return cod


if __name__ == '__main__':
    sys.exit(main(sys.argv))
