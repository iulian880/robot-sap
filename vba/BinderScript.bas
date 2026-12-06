Attribute VB_Name = "BinderScript"
'
' =====================================================================
'  ROBOT SAP   (C) 2026 Iulian Petcu. Toate drepturile rezervate.
'  Utilizare permisa doar sub licenta. Vezi fisierul LICENTA.md.
' =====================================================================
Option Explicit

' GENERAT de tools/gen_binder_script.py din tools/binder_spares.py (v3.47). Nu edita de mana.
' Text() = scriptul Python al binder-ului Spares; Binder.bas il scrie pe disc si il porneste cu py.
' v3.92: textul e impartit in bucati de cel mult 200 de randuri (o procedura VBA are o marime limitata).
Public Function Text() As String
    Text = Parte1() & Parte2() & Parte3() & Parte4() & Parte5()
End Function

Private Function Parte1() As String
    Dim s As String

    s = s & """""""Robot SAP - binder-ul unui tichet Spares (v3.47) si fisierele facturii EP1 (v3.48)." & vbLf
    s = s & "" & vbLf
    s = s & "Folosire:  py -3 binder_spares.py <lucru> <dosar_tinta>" & vbLf
    s = s & "  <lucru>\\atasamente\\*   atasamentele tichetului, asa cum vin din ServiceNow" & vbLf
    s = s & "  <lucru>\\pdf\\<baza>.pdf  fisierele Excel tiparite de robot cu Excel (potrivite pe pagina)" & vbLf
    s = s & "Scrie <dosar_tinta>\\Binder1.pdf (alte fisiere din dosar nu se ating) si <lucru>\\rezultat.txt:" & vbLf
    s = s & "  OK<TAB><cale binder><TAB><pagini><TAB><note>   sau   EROARE<TAB><mesaj>" & vbLf
    s = s & "Ordinea: formularul (Spares, Chargeable sau JackR_EP1), checklist-ul, aprobarile RBGA, celelalte PDF-uri, Mark-Up, alte Excel-uri." & vbLf
    s = s & "Fisierele cu acelasi continut intra o singura data (se pastreaza numele fara sufix _<6 hex> / "" (2)""). Emailul .msg nu intra; din el" & vbLf
    s = s & "se iau RBGA-*.pdf doar daca aprobarea nu e si ca PDF separat." & vbLf
    s = s & "" & vbLf
    s = s & "Moduri pentru factura EP1 (raspuns pe stdout, codul de iesire spune rezultatul):" & vbLf
    s = s & "  verifica <pdf> <numar>          OK, iesire 0 daca numarul (intreg) e in textul PDF-ului; 1 daca nu; 2 la eroare" & vbLf
    s = s & "  final <binder> <pagina> <dest>  dest = binder-ul cu primele pagini inlocuite de <pagina> (formularul cu numarul);" & vbLf
    s = s & "                                  Binder1.pdf se sterge daca dest e in acelasi dosar; iesire 0 / 1" & vbLf
    s = s & "  uneste <dest> <pdf> <pdf>...    dest = PDF-urile unul dupa altul (dest poate fi si primul dintre ele); iesire 0 / 1" & vbLf
    s = s & "  mediu                           v3.79: pypdf se poate folosi? iesire 0 (da) / 3 (lipseste pypdf); extract-msg doar ca nota" & vbLf
    s = s & "  ocr_ep1 <pdf> <rezultat>         citeste Invoice Request Form scanat, cu Tesseract; rezultat UTF-8, iesire 0 / 1" & vbLf
    s = s & "                                  (v3.93: si <rezultat>.pid / .stare cat lucreaza; se opreste singur dupa 120 s)" & vbLf
    s = s & "  dependinte <rezultat> [instaleaza]  v3.92: pypdf, Pillow, extract-msg si Tesseract (eng); cu instaleaza, pune ce" & vbLf
    s = s & "                                  lipseste (pip --user, Tesseract pentru utilizator); rezultat UTF-8, iesire 0 / 1" & vbLf
    s = s & "                                  (v3.93: pornit in fundal; .pid / .stare, jurnal in %LOCALAPPDATA%\\RobotSAP\\instalare.log," & vbLf
    s = s & "                                  oprire singura dupa 14 minute; totul gata -> dependinte.ok, Excel nu mai verifica)" & vbLf
    s = s & "Fisierele robotului deja atasate pe tichet (<nr>_<tichet>.pdf si <nr>.pdf langa el) nu intra in binder (v3.79)." & vbLf
    s = s & "Fisierul tinta se scrie intai ca <dest>.nou si se muta peste dest doar daca totul a mers." & vbLf
    s = s & """""""" & vbLf
    s = s & "import hashlib" & vbLf
    s = s & "import importlib.util" & vbLf
    s = s & "import ntpath" & vbLf
    s = s & "import os" & vbLf
    s = s & "import re" & vbLf
    s = s & "import shutil" & vbLf
    s = s & "import struct" & vbLf
    s = s & "import subprocess" & vbLf
    s = s & "import sys" & vbLf
    s = s & "import tempfile" & vbLf
    s = s & "import threading" & vbLf
    s = s & "import time" & vbLf
    s = s & "import urllib.parse" & vbLf
    s = s & "import urllib.request" & vbLf
    s = s & "import zlib" & vbLf
    s = s & "from decimal import Decimal" & vbLf
    s = s & "from io import BytesIO" & vbLf
    s = s & "" & vbLf
    s = s & "FORMULAR = 'commercial spares invoice request form'" & vbLf
    s = s & "CHECKLIST = 'manual invoice request checklist'   # v3.73: oriunde in nume (si cu prefix de client)" & vbLf
    s = s & "MARKUP = 'new mark-up'" & vbLf
    s = s & "EXCEL = ('.xlsx', '.xlsm', '.xls')" & vbLf
    s = s & "FARA_FEREASTRA = getattr(subprocess, 'CREATE_NO_WINDOW', 0)" & vbLf
    s = s & "# v3.93: OCR-ul nu mai tine Excel la nesfarsit: se opreste singur dupa LIMITA_OCR secunde (Excel asteapta OCR_LIMITA_SEC" & vbLf
    s = s & "# = 150 s), Tesseract dupa TESSERACT_SEC; imaginile mai mari de LATURA_OCR px se micsoreaza (~300 dpi pe A4)." & vbLf
    s = s & "LIMITA_OCR = 120" & vbLf
    s = s & "TESSERACT_SEC = 60" & vbLf
    s = s & "LATURA_OCR = 3600" & vbLf
    s = s & "COPII = []" & vbLf
    s = s & "# v3.92: instalarea automata (Panou: PORNESTE). Pachetele pip ale robotului, cu modulul lor, in ordinea instalarii." & vbLf
    s = s & "PACHETE = (('pypdf', 'pypdf'), ('Pillow', 'PIL'), ('extract-msg', 'extract_msg'))" & vbLf
    s = s & "# Instalatorul Tesseract (UB Mannheim, NSIS) de pe pagina oficiala; suma SHA-256 verificata la 01.12.2026." & vbLf
    s = s & "TESSERACT_URL = ('https://github.com/tesseract-ocr/tesseract/releases/download/5.5.3/'" & vbLf
    s = s & "                 'tesseract-ocr-w64-setup-5.5.3.20260724.exe')" & vbLf
    s = s & "TESSERACT_SHA256 = 'bee9e3434bd94fd65387d9be28cd467a41f61b1275383b55b0f59a1331270ae4'" & vbLf
    s = s & "PYPI = 'https://pypi.org/simple/pip/'" & vbLf
    s = s & "TESSERACT_CHEIE = r'Software\Microsoft\Windows\CurrentVersion\Uninstall\Tesseract-OCR'" & vbLf
    s = s & "# v3.93: instalarea automata se opreste singura dupa atat (Excel o asteapta cel mult 900 s, DEP_LIMITA_SEC)" & vbLf
    s = s & "LIMITA_DEPENDINTE = 840" & vbLf
    s = s & "# v3.93: continutul lui dependinte.ok (BinderLogica.DEP_MARCAJ); alt pachet nou = alt text = o noua verificare" & vbLf
    s = s & "MARCAJ = 'pypdf, Pillow, extract-msg, Tesseract eng'" & vbLf
    s = s & "LACATE = []" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def amprenta(cale):" & vbLf
    s = s & "    with open(cale, 'rb') as h:" & vbLf
    s = s & "        return hashlib.md5(h.read()).hexdigest()" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def dubluri(fisiere, dosar):" & vbLf
    s = s & "    """"""Numele de sters: din fiecare grup cu acelasi continut ramane unul singur, de preferat cel fara sufix de copie" & vbLf
    s = s & "    (_<6 hex> pus de ServiceNow, "" (2)"" pus la descarcare), apoi primul dupa nume.""""""" & vbLf
    s = s & "    grupe = {}" & vbLf
    s = s & "    for f in fisiere:" & vbLf
    s = s & "        grupe.setdefault(amprenta(os.path.join(dosar, f)), []).append(f)" & vbLf
    s = s & "    sterse = set()" & vbLf
    s = s & "    for g in grupe.values():" & vbLf
    s = s & "        if len(g) > 1:" & vbLf
    s = s & "            pastrat = min(g, key=lambda f: (bool(re.search(r'(_[0-9a-fA-F]{6}| \(\d+\))\.\w+$', f)), f.lower()))" & vbLf
    s = s & "            sterse |= {f for f in g if f != pastrat}" & vbLf
    s = s & "    return sterse" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def aprobari_din_email(msg, dest, note):" & vbLf
    s = s & "    """"""RBGA-*.pdf atasate in emailul .msg -> dest; intoarce caile scrise.""""""" & vbLf
    s = s & "    gasite = []" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        import extract_msg" & vbLf
    s = s & "        mesaj = extract_msg.Message(msg)            # pastrat cat se citesc atasamentele" & vbLf
    s = s & "        try:" & vbLf
    s = s & "            for at in mesaj.attachments:" & vbLf
    s = s & "                nume = os.path.basename(at.longFilename or at.shortFilename or '')" & vbLf
    s = s & "                if nume.lower().startswith('rbga') and nume.lower().endswith('.pdf') and isinstance(at.data, bytes):" & vbLf
    s = s & "                    cale = os.path.join(dest, nume)" & vbLf
    s = s & "                    with open(cale, 'wb') as h:" & vbLf
    s = s & "                        h.write(at.data)" & vbLf
    s = s & "                    gasite.append(cale)" & vbLf
    s = s & "        finally:" & vbLf
    s = s & "            mesaj.close()" & vbLf
    s = s & "    except Exception as e:                          # email stricat sau biblioteca lipsa: binder-ul merge mai departe" & vbLf
    s = s & "        note.append('email necitit %s (%s)' % (os.path.basename(msg), type(e).__name__))" & vbLf
    s = s & "    return sorted(gasite, key=lambda c: os.path.basename(c).lower())" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def ale_robotului(fisiere, tichet):" & vbLf
    s = s & "    """"""v3.79: fisierele puse de robot pe tichet la o inchidere de dinainte: binder-ul final <nr>_<tichet>.pdf si factura" & vbLf
    s = s & "    <nr>.pdf a aceluiasi <nr>. Fara tichet nu se scoate nimic (un PDF cu nume de numar poate fi un PO).""""""" & vbLf
    s = s & "    if not tichet:" & vbLf
    s = s & "        return set()" & vbLf
    s = s & "    finale = {}" & vbLf
    s = s & "    for f in fisiere:" & vbLf
    s = s & "        m = re.match(r'^(\d{4,})_' + re.escape(tichet) + r'(?: \(\d+\))?\.pdf$', f, re.I)" & vbLf
    s = s & "        if m:" & vbLf
    s = s & "            finale[f] = m.group(1)" & vbLf
    s = s & "    numere = set(finale.values())" & vbLf
    s = s & "    facturi = {f for f in fisiere if re.match(r'^(\d{4,})(?: \(\d+\))?\.pdf$', f, re.I)" & vbLf
    s = s & "               and re.match(r'^(\d{4,})', f).group(1) in numere}" & vbLf
    s = s & "    return set(finale) | facturi" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def tichet_din_tinta(tinta):" & vbLf
    s = s & "    """"""Numarul tichetului din numele dosarului tinta (<numar> <titlu>); '' daca nu incepe cu un numar de tichet.""""""" & vbLf
    s = s & "    m = re.match(r'^([A-Za-z]{2,}\d{5,})\b', os.path.basename(os.path.normpath(tinta or '')))" & vbLf
    s = s & "    return m.group(1) if m else ''" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def ordine(lucru, note, tichet=''):" & vbLf
    s = s & "    """"""Caile PDF in ordinea din binder.""""""" & vbLf
    s = s & "    atas = os.path.join(lucru, 'atasamente')" & vbLf
    s = s & "    exp = os.path.join(lucru, 'pdf')" & vbLf
    s = s & "    fisiere = sorted(os.listdir(atas), key=str.lower)" & vbLf
    s = s & "    if not fisiere:" & vbLf
    s = s & "        raise ValueError('niciun atasament in ' + atas)" & vbLf
    s = s & "    robot = ale_robotului(fisiere, tichet)" & vbLf
    s = s & "    if robot:" & vbLf
    s = s & "        note.append('fisierele robotului de la o inchidere anterioara nu intra: ' + ', '.join(sorted(robot)))" & vbLf
    s = s & "        fisiere = [f for f in fisiere if f not in robot]" & vbLf
    s = s & "        if not fisiere:" & vbLf
    s = s & "            raise ValueError('niciun atasament in afara fisierelor robotului in ' + atas)" & vbLf
    s = s & "    sterse = dubluri(fisiere, atas)" & vbLf
    s = s & "    if sterse:" & vbLf
    s = s & "        note.append('dublura stearsa: ' + ', '.join(sorted(sterse)))" & vbLf
    s = s & "    fisiere = [f for f in fisiere if f not in sterse]" & vbLf
    s = s & "" & vbLf
    s = s & "    def export(f):" & vbLf
    s = s & "        cale = os.path.join(exp, os.path.splitext(f)[0] + '.pdf')" & vbLf
    s = s & "        if os.path.exists(cale):" & vbLf
    s = s & "            return [cale]" & vbLf
    s = s & "        note.append('fara PDF din Excel: ' + f)" & vbLf
    s = s & "        return []" & vbLf
    s = s & "" & vbLf
    s = s & "    excel = [f for f in fisiere if f.lower().endswith(EXCEL)]" & vbLf
    s = s & "    form_marcate = set()" & vbLf
    s = s & "    marcaj = os.path.join(lucru, 'formular.txt')" & vbLf
    s = s & "    if os.path.exists(marcaj):" & vbLf
    s = s & "        form_marcate = {l.strip().lower() for l in open(marcaj, encoding='utf-8-sig') if l.strip()}" & vbLf
    s = s & "    form = [f for f in excel if FORMULAR in f.lower() or f.lower() in form_marcate]" & vbLf
    s = s & "    chk = [f for f in excel if f not in form and CHECKLIST in f.lower()]" & vbLf
    s = s & "    mu = [f for f in excel if f not in form + chk and f.lower().startswith(MARKUP)]" & vbLf
    s = s & "    alte_excel = [f for f in excel if f not in form + chk + mu]" & vbLf
    s = s & "    pdfuri = [f for f in fisiere if f.lower().endswith('.pdf')]" & vbLf
    s = s & "    rbga = [f for f in pdfuri if f.lower().startswith('rbga')]" & vbLf
    s = s & "    alte_pdf = [f for f in pdfuri if f not in rbga]" & vbLf
    s = s & "    emailuri = [f for f in fisiere if f.lower().endswith('.msg')]" & vbLf
    s = s & "    restul = [f for f in fisiere if f not in excel + pdfuri + emailuri]" & vbLf
    s = s & "" & vbLf
    s = s & "    aprobari = [os.path.join(atas, f) for f in rbga]" & vbLf
    s = s & "    if not aprobari:" & vbLf
    s = s & "        dest = os.path.join(lucru, 'din_email')" & vbLf
    s = s & "        os.makedirs(dest, exist_ok=True)" & vbLf
    s = s & "        for m in emailuri:" & vbLf
    s = s & "            aprobari += aprobari_din_email(os.path.join(atas, m), dest, note)" & vbLf
    s = s & "        if not aprobari:" & vbLf
    s = s & "            note.append('fara aprobare RBGA')" & vbLf
    s = s & "    if restul:" & vbLf
    s = s & "        note.append('nu intra in binder: ' + ', '.join(restul))" & vbLf
    s = s & "" & vbLf
    s = s & "    cerere = os.path.join(lucru, 'cerere_principala.pdf')" & vbLf
    s = s & "    cai = [cerere] if os.path.isfile(cerere) else []" & vbLf
    s = s & "    for f in form + chk:" & vbLf
    s = s & "        cai += export(f)" & vbLf
    s = s & "    cai += sorted(aprobari, key=lambda c: os.path.basename(c).lower()) + [os.path.join(atas, f) for f in alte_pdf]" & vbLf
    s = s & "    for f in mu + alte_excel:" & vbLf
    s = s & "        cai += export(f)" & vbLf
    s = s & "    unice, vazute = [], set()                       # aceeasi aprobare din doua emailuri: o singura data" & vbLf
    s = s & "    for c in cai:" & vbLf
    s = s & "        a = amprenta(c)" & vbLf
    s = s & "        if a not in vazute:" & vbLf
    s = s & "            vazute.add(a)" & vbLf
    s = s & "            unice.append(c)" & vbLf
    s = s & "    return unice" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def scrie(w, dest):" & vbLf
    Parte1 = s
End Function

Private Function Parte2() As String
    Dim s As String

    s = s & "    nou = None" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        with tempfile.NamedTemporaryFile(dir=os.path.dirname(os.path.abspath(dest)), suffix='.nou', delete=False) as h:" & vbLf
    s = s & "            nou = h.name" & vbLf
    s = s & "            w.write(h)" & vbLf
    s = s & "        os.replace(nou, dest)" & vbLf
    s = s & "    finally:" & vbLf
    s = s & "        if nou is not None and os.path.exists(nou):" & vbLf
    s = s & "            os.remove(nou)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_verifica(cale, numar):" & vbLf
    s = s & "    from pypdf import PdfReader" & vbLf
    s = s & "    if not numar.strip():" & vbLf
    s = s & "        return False" & vbLf
    s = s & "    text = ' '.join((pg.extract_text() or '') for pg in PdfReader(cale).pages)" & vbLf
    s = s & "    return re.search(r'(?<!\d)' + re.escape(numar.strip()) + r'(?!\d)', text) is not None" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_final(binder, pagina, dest):" & vbLf
    s = s & "    from pypdf import PdfReader, PdfWriter" & vbLf
    s = s & "    noi, vechi = PdfReader(pagina).pages, PdfReader(binder).pages" & vbLf
    s = s & "    w = PdfWriter()" & vbLf
    s = s & "    for pg in list(noi) + list(vechi)[len(noi):]:" & vbLf
    s = s & "        w.add_page(pg)" & vbLf
    s = s & "    scrie(w, dest)" & vbLf
    s = s & "    if os.path.normcase(os.path.abspath(os.path.dirname(binder))) == os.path.normcase(os.path.abspath(os.path.dirname(dest))) \" & vbLf
    s = s & "            and os.path.normcase(os.path.abspath(binder)) != os.path.normcase(os.path.abspath(dest)):" & vbLf
    s = s & "        os.remove(binder)" & vbLf
    s = s & "    return len(w.pages)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_uneste(dest, cai):" & vbLf
    s = s & "    from pypdf import PdfReader, PdfWriter" & vbLf
    s = s & "    w = PdfWriter()" & vbLf
    s = s & "    for c in cai:" & vbLf
    s = s & "        pagini = PdfReader(c).pages" & vbLf
    s = s & "        if not len(pagini):" & vbLf
    s = s & "            raise ValueError('PDF fara pagini: ' + os.path.basename(c))" & vbLf
    s = s & "        for pg in pagini:" & vbLf
    s = s & "            w.add_page(pg)" & vbLf
    s = s & "    scrie(w, dest)" & vbLf
    s = s & "    return len(w.pages)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_mediu():" & vbLf
    s = s & "    """"""v3.79: 0 = pypdf se poate folosi (binder, factura EP1); 3 = lipseste. extract-msg lipsa e doar o nota.""""""" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        import pypdf  # noqa: F401" & vbLf
    s = s & "    except Exception as e:" & vbLf
    s = s & "        marcheaza_dependinte(False)" & vbLf
    s = s & "        print('EROARE\tpypdf: %s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' ')))" & vbLf
    s = s & "        return 3" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        import extract_msg  # noqa: F401" & vbLf
    s = s & "        nota = ''" & vbLf
    s = s & "    except Exception:" & vbLf
    s = s & "        marcheaza_dependinte(False)" & vbLf
    s = s & "        nota = 'extract-msg lipseste (aprobarea din email nu se poate scoate)'" & vbLf
    s = s & "    print('OK\t' + nota)" & vbLf
    s = s & "    return 0" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def camp_ocr(text, eticheta, nume, format_valoare=None):" & vbLf
    s = s & "    valori = re.findall(r'^[ \t]*(?:' + eticheta + r')[ \t]*:?[ \t]*([^\r\n]*)$', text, flags=re.I | re.M)" & vbLf
    s = s & "    if len(valori) != 1:" & vbLf
    s = s & "        raise ValueError('OCR: nu am identificat un singur camp ' + nume)" & vbLf
    s = s & "    valoare = ' '.join(valori[0].split()).strip(' |_')" & vbLf
    s = s & "    if format_valoare is not None and not re.fullmatch(format_valoare, valoare):" & vbLf
    s = s & "        raise ValueError('OCR: valoare neclara la ' + nume)" & vbLf
    s = s & "    return valoare" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def campuri_cerere_ep1(text):" & vbLf
    s = s & "    text = text.replace('\r\n', '\n').replace('\r', '\n')    # v3.94: Tesseract pe Windows poate scrie CRLF" & vbLf
    s = s & "    if not re.search(r'^[ \t]*Invoice Request Form[ \t]*$', text, flags=re.I | re.M):" & vbLf
    s = s & "        raise ValueError('OCR: PDF-ul nu are titlul Invoice Request Form')" & vbLf
    s = s & "    if re.search(r'^Invoice\s+Number\s*:?[^\r\n]*[0-9]{6,}', text, flags=re.I | re.M):" & vbLf
    s = s & "        raise ValueError('OCR: formularul are deja un Invoice Number')" & vbLf
    s = s & "    client = camp_ocr(text, r'Account Number\s*:?\s*(?:\(if app\.\))?', 'Account Number', r'[0-9]{8}')" & vbLf
    s = s & "    cont = camp_ocr(text, 'General Ledger Code', 'General Ledger Code', r'[0-9]{10}')" & vbLf
    s = s & "    centru = camp_ocr(text, 'Cost Centre', 'Cost Centre', r'(?:[0-9]{6})?')" & vbLf
    s = s & "    contact = camp_ocr(text, r'Contact Name\s*/\s*Reference No', 'Contact Name/Reference No')" & vbLf
    s = s & "    sectiuni = re.split(r'^\s*Text\s*/\s*description\s+to\s+be\s+entered\s+on\b', text, flags=re.I | re.M)" & vbLf
    s = s & "    if len(sectiuni) != 2:" & vbLf
    s = s & "        raise ValueError('OCR: lipseste sectiunea Text/description')" & vbLf
    s = s & "    corp = re.split(r'^[ \t]*(?:Please\s*tick|Any other details)', sectiuni[1], maxsplit=1, flags=re.I | re.M)[0]" & vbLf
    s = s & "    descriere = ' '.join(re.sub(r'\binvoice\s*:', '', corp, flags=re.I).split()).strip(' |_')" & vbLf
    s = s & "    if not descriere:" & vbLf
    s = s & "        raise ValueError('OCR: Text/description e gol')" & vbLf
    s = s & "" & vbLf
    s = s & "    simboluri = {'\u00a3': 'GBP', '\u20ac': 'EUR', '$': 'USD'}" & vbLf
    s = s & "    monede = set()" & vbLf
    s = s & "    sume = []" & vbLf
    s = s & "    for eticheta in ('Net', 'VAT', 'Gross'):" & vbLf
    s = s & "        brut = camp_ocr(sectiuni[0], eticheta, eticheta)" & vbLf
    s = s & "        potrivire = re.fullmatch(r'(?:(GBP|EUR|USD|[\u00a3\u20ac$])\s*)?([0-9]+(?:,[0-9]{3})*(?:\.[0-9]{1,2})?)', brut)" & vbLf
    s = s & "        if potrivire is None:" & vbLf
    s = s & "            raise ValueError('OCR: suma neclara la ' + eticheta)" & vbLf
    s = s & "        simbol, numar = potrivire.groups()" & vbLf
    s = s & "        if simbol:" & vbLf
    s = s & "            monede.add(simboluri.get(simbol, simbol))" & vbLf
    s = s & "        sume.append(Decimal(numar.replace(',', '')))" & vbLf
    s = s & "    suma_antet = camp_ocr(sectiuni[0], 'Amount', 'Amount')" & vbLf
    s = s & "    antet = re.match(r'^(GBP|EUR|USD|[\u00a3\u20ac$])', suma_antet)" & vbLf
    s = s & "    if antet:" & vbLf
    s = s & "        simbol = antet[1]" & vbLf
    s = s & "        monede.add(simboluri.get(simbol, simbol))" & vbLf
    s = s & "    if len(monede) != 1:" & vbLf
    s = s & "        raise ValueError('OCR: moneda lipseste sau difera intre sume')" & vbLf
    s = s & "    net, tva, total = sume" & vbLf
    s = s & "    if not (net > 0 and net + tva == total):" & vbLf
    s = s & "        raise ValueError('OCR: Net + VAT trebuie sa dea Gross, cu Net pozitiv')" & vbLf
    s = s & "    return (client, cont, centru, monede.pop(), *(format(s, '.2f') for s in sume), contact, descriere)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def png_din_flate(latime, inaltime, biti, culori, date):" & vbLf
    s = s & "    """"""v3.93: un flux Flate cu predictor PNG (Predictor >= 10) dintr-un PDF este chiar IDAT-ul unui PNG." & vbLf
    s = s & "    Cu antetul PNG pus in fata, Pillow il decodeaza in C (pypdf aplica predictorul rand cu rand, in Python: minute).""""""" & vbLf
    s = s & "    def bucata(nume, continut):" & vbLf
    s = s & "        return struct.pack('>I', len(continut)) + nume + continut + struct.pack('>I', zlib.crc32(nume + continut))" & vbLf
    s = s & "    antet = struct.pack('>IIBBBBB', latime, inaltime, biti, 0 if culori == 1 else 2, 0, 0, 0)" & vbLf
    s = s & "    return b'\x89PNG\r\n\x1a\n' + bucata(b'IHDR', antet) + bucata(b'IDAT', date) + bucata(b'IEND', b'')" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def unul(valoare):" & vbLf
    s = s & "    """"""/Filter si /DecodeParms pot fi si liste cu un singur element.""""""" & vbLf
    s = s & "    if isinstance(valoare, list):" & vbLf
    s = s & "        return valoare[0] if len(valoare) == 1 else None" & vbLf
    s = s & "    return valoare" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def imagine_rapida(obiect):" & vbLf
    s = s & "    """"""v3.93: imaginea Flate + predictor PNG, gri sau RGB, fara /Decode, ca PNG pentru Pillow; None = alt fel.""""""" & vbLf
    s = s & "    from PIL import Image" & vbLf
    s = s & "" & vbLf
    s = s & "    filtru, parametri = unul(obiect.get('/Filter')), unul(obiect.get('/DecodeParms'))" & vbLf
    s = s & "    if filtru != '/FlateDecode' or parametri is None or '/Decode' in obiect:" & vbLf
    s = s & "        return None" & vbLf
    s = s & "    parametri = parametri.get_object()" & vbLf
    s = s & "    spatiu = obiect.get('/ColorSpace')" & vbLf
    s = s & "    spatiu = spatiu.get_object() if spatiu is not None else None" & vbLf
    s = s & "    if isinstance(spatiu, list) and len(spatiu) == 2 and spatiu[0] == '/ICCBased':" & vbLf
    s = s & "        culori = int(spatiu[1].get_object().get('/N', 0))" & vbLf
    s = s & "    else:" & vbLf
    s = s & "        culori = {'/DeviceGray': 1, '/DeviceRGB': 3}.get(spatiu, 0)" & vbLf
    s = s & "    latime, inaltime, biti = int(obiect['/Width']), int(obiect['/Height']), int(obiect.get('/BitsPerComponent', 8))" & vbLf
    s = s & "    if (int(parametri.get('/Predictor', 1)) < 10 or int(parametri.get('/Colors', 1)) != culori" & vbLf
    s = s & "            or int(parametri.get('/BitsPerComponent', 8)) != biti or int(parametri.get('/Columns', 1)) != latime" & vbLf
    s = s & "            or (culori, biti) not in ((1, 1), (1, 8), (3, 8))):" & vbLf
    s = s & "        return None" & vbLf
    s = s & "    imagine = Image.open(BytesIO(png_din_flate(latime, inaltime, biti, culori, obiect._data)))" & vbLf
    s = s & "    imagine.load()" & vbLf
    s = s & "    return imagine" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def imagine_scan(pagina):" & vbLf
    s = s & "    """"""v3.93: imaginea scanata a paginii; Flate + predictor PNG pe drumul rapid, restul prin pypdf.""""""" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        xobiecte = pagina['/Resources']['/XObject']" & vbLf
    s = s & "        imagini = [x.get_object() for x in xobiecte.values() if x.get_object().get('/Subtype') == '/Image']" & vbLf
    s = s & "        if len(imagini) == 1:" & vbLf
    s = s & "            imagine = imagine_rapida(imagini[0])" & vbLf
    s = s & "            if imagine is not None:" & vbLf
    s = s & "                return imagine" & vbLf
    s = s & "    except Exception:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "    return pagina.images[0].image" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def pregateste_ocr(imagine, rotatie=0, latura=LATURA_OCR):" & vbLf
    s = s & "    """"""v3.93: rotita ca pagina, micsorata daca e mai mare decat ~300 dpi pe A4 (Tesseract ar lucra de cateva ori mai" & vbLf
    s = s & "    mult), in modurile pe care PNG le stie. -> octetii PNG pentru Tesseract.""""""" & vbLf
    s = s & "    if rotatie:" & vbLf
    s = s & "        imagine = imagine.rotate(-rotatie, expand=True)" & vbLf
    s = s & "    if imagine.mode not in ('1', 'L', 'RGB'):" & vbLf
    s = s & "        imagine = imagine.convert('RGB')" & vbLf
    s = s & "    if max(imagine.size) > latura:" & vbLf
    s = s & "        imagine = imagine.convert('L' if imagine.mode == '1' else imagine.mode)" & vbLf
    s = s & "        imagine.thumbnail((latura, latura))" & vbLf
    s = s & "    iesire = BytesIO()" & vbLf
    s = s & "    imagine.save(iesire, format='PNG', compress_level=1)" & vbLf
    s = s & "    return iesire.getvalue(), imagine.size" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def ruleaza(comanda, timeout, intrare=None, env=None):" & vbLf
    s = s & "    """"""v3.93: ca subprocess.run(capture_output=True, timeout=...), fara fereastra; procesul e tinut in COPII, ca ceasul" & vbLf
    s = s & "    (paznic) sa-l poata opri: Tesseract, pip, PowerShell, instalatorul.""""""" & vbLf
    s = s & "    proces = subprocess.Popen(comanda, stdin=subprocess.DEVNULL if intrare is None else subprocess.PIPE," & vbLf
    s = s & "                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, creationflags=FARA_FEREASTRA)" & vbLf
    s = s & "    COPII.append(proces)" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        iesire, erori = proces.communicate(intrare, timeout=timeout)" & vbLf
    s = s & "    except subprocess.TimeoutExpired:" & vbLf
    s = s & "        proces.kill()" & vbLf
    s = s & "        proces.communicate()" & vbLf
    s = s & "        raise" & vbLf
    s = s & "    finally:" & vbLf
    s = s & "        COPII.remove(proces)" & vbLf
    s = s & "    return subprocess.CompletedProcess(comanda, proces.returncode, iesire, erori)" & vbLf
    Parte2 = s
End Function

Private Function Parte3() As String
    Dim s As String

    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def ruleaza_copil(comanda, intrare, timeout):" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        r = ruleaza(comanda, timeout, intrare)" & vbLf
    s = s & "    except subprocess.TimeoutExpired:" & vbLf
    s = s & "        raise ValueError('OCR: Tesseract nu a terminat in %d s' % timeout) from None" & vbLf
    s = s & "    return r.returncode, r.stdout" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def citeste_cerere_ep1(cale, progres=lambda text: None):" & vbLf
    s = s & "    from pypdf import PdfReader" & vbLf
    s = s & "" & vbLf
    s = s & "    executabil = cauta_tesseract()" & vbLf
    s = s & "    if not executabil:" & vbLf
    s = s & "        marcheaza_dependinte(False)" & vbLf
    s = s & "        raise ValueError('OCR: lipseste Tesseract cu limba engleza (PORNESTE il instaleaza; vezi GHID).')" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        import PIL  # noqa: F401" & vbLf
    s = s & "    except ImportError as e:" & vbLf
    s = s & "        marcheaza_dependinte(False)" & vbLf
    s = s & "        raise ValueError('OCR: lipseste Pillow in Python-ul robotului (PORNESTE il instaleaza; vezi GHID).') from e" & vbLf
    s = s & "    progres('deschid PDF-ul')" & vbLf
    s = s & "    pagini = PdfReader(cale).pages" & vbLf
    s = s & "    if not len(pagini) or len(pagini[0].images) != 1:" & vbLf
    s = s & "        raise ValueError('OCR: prima pagina trebuie sa fie o singura imagine scanata')" & vbLf
    s = s & "    progres('extrag imaginea scanata')" & vbLf
    s = s & "    imagine = imagine_scan(pagini[0])" & vbLf
    s = s & "    progres('pregatesc imaginea (%dx%d px)' % imagine.size)" & vbLf
    s = s & "    intrare, marime = pregateste_ocr(imagine, pagini[0].rotation)" & vbLf
    s = s & "    progres('Tesseract citeste scanul (%dx%d px)' % marime)" & vbLf
    s = s & "    cod, iesire = ruleaza_copil([executabil, 'stdin', 'stdout', '-l', 'eng', '--psm', '4'], intrare, TESSERACT_SEC)" & vbLf
    s = s & "    if cod:" & vbLf
    s = s & "        marcheaza_dependinte(False)                     # poate lipseste limba engleza: PORNESTE verifica din nou" & vbLf
    s = s & "        raise ValueError('OCR: Tesseract nu a putut citi scanul in engleza')" & vbLf
    s = s & "    progres('verific campurile')" & vbLf
    s = s & "    return campuri_cerere_ep1(iesire.decode('utf-8', 'replace'))" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def paznic(rezultat, limita, mesaj, jurnal=lambda text: None):" & vbLf
    s = s & "    """"""v3.93: pentru un mod pornit de Excel fara asteptare. Scrie <rezultat>.pid; progres(text) -> <rezultat>.stare" & vbLf
    s = s & "    (etapa pe care Excel o arata pe Panou); termina(rand) scrie rezultatul o singura data (atomic). Dupa limita secunde" & vbLf
    s = s & "    opreste copiii (Tesseract, pip, instalatorul), scrie EROARE cu mesaj % (limita, etapa) si iese. -> (progres, termina, ceas)""""""" & vbLf
    s = s & "    etapa = ['pornesc']" & vbLf
    s = s & "    scris = threading.Lock()" & vbLf
    s = s & "" & vbLf
    s = s & "    def progres(text):" & vbLf
    s = s & "        etapa[0] = text" & vbLf
    s = s & "        jurnal(text)" & vbLf
    s = s & "        try:" & vbLf
    s = s & "            scrie_atomic(rezultat + '.stare', text)" & vbLf
    s = s & "        except OSError:" & vbLf
    s = s & "            pass" & vbLf
    s = s & "" & vbLf
    s = s & "    def termina(rand):" & vbLf
    s = s & "        if scris.acquire(blocking=False):" & vbLf
    s = s & "            jurnal('rezultat: ' + (rand[0] if rand[0] == 'OK' else ' | '.join(rand)))   # fara campurile formularului" & vbLf
    s = s & "            scrie_atomic(rezultat, '\t'.join(rand))" & vbLf
    s = s & "            return True" & vbLf
    s = s & "        return False" & vbLf
    s = s & "" & vbLf
    s = s & "    def prea_lung():" & vbLf
    s = s & "        for proces in list(COPII):" & vbLf
    s = s & "            try:" & vbLf
    s = s & "                proces.kill()" & vbLf
    s = s & "            except OSError:" & vbLf
    s = s & "                pass" & vbLf
    s = s & "        for lacat in list(LACATE):" & vbLf
    s = s & "            try:" & vbLf
    s = s & "                os.remove(lacat)" & vbLf
    s = s & "            except OSError:" & vbLf
    s = s & "                pass" & vbLf
    s = s & "        try:" & vbLf
    s = s & "            termina(('EROARE', mesaj % (limita, etapa[0])))" & vbLf
    s = s & "        finally:" & vbLf
    s = s & "            os._exit(1)" & vbLf
    s = s & "" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        scrie_atomic(rezultat + '.pid', str(os.getpid()))" & vbLf
    s = s & "    except OSError:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "    ceas = threading.Timer(limita, prea_lung)" & vbLf
    s = s & "    ceas.daemon = True" & vbLf
    s = s & "    ceas.start()" & vbLf
    s = s & "    return progres, termina, ceas" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_ocr_ep1(cale, rezultat, limita=LIMITA_OCR):" & vbLf
    s = s & "    """"""Scrie <rezultat> (atomic) la sfarsit; v3.93: <rezultat>.pid si <rezultat>.stare (etapa) cat lucreaza, iar dupa" & vbLf
    s = s & "    limita secunde se opreste singur, cu etapa la care a ramas (Excel nu mai asteapta la nesfarsit).""""""" & vbLf
    s = s & "    jurnal_instalare('pornesc OCR (Python %s)' % sys.version.split()[0], 'ocr.log')" & vbLf
    s = s & "    progres, termina, ceas = paznic(rezultat, limita, 'OCR: nu a terminat in %d s (ramas la: %s)'," & vbLf
    s = s & "                                    lambda text: jurnal_instalare(text, 'ocr.log'))" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        rand = ('OK', *citeste_cerere_ep1(cale, progres))" & vbLf
    s = s & "    except Exception as e:" & vbLf
    s = s & "        rand = ('EROARE', ' '.join(str(e).split()))" & vbLf
    s = s & "    ceas.cancel()" & vbLf
    s = s & "    if not termina(rand):" & vbLf
    s = s & "        time.sleep(5)                                   # ceasul tocmai scrie EROARE si opreste procesul" & vbLf
    s = s & "    return 0 if rand[0] == 'OK' else 1" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def candidati_tesseract(mediu):" & vbLf
    s = s & "    """"""v3.92: tesseract.exe in Program Files sau instalat doar pentru utilizator (LOCALAPPDATA).""""""" & vbLf
    s = s & "    baze = [mediu.get(cheie) for cheie in ('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432')]" & vbLf
    s = s & "    local = mediu.get('LOCALAPPDATA')" & vbLf
    s = s & "    if local:" & vbLf
    s = s & "        baze += [ntpath.join(local, 'Programs'), local]" & vbLf
    s = s & "    cai = []" & vbLf
    s = s & "    for baza in baze:" & vbLf
    s = s & "        cale = ntpath.join(baza, 'Tesseract-OCR', 'tesseract.exe') if baza else ''" & vbLf
    s = s & "        if cale and cale not in cai:" & vbLf
    s = s & "            cai.append(cale)" & vbLf
    s = s & "    return cai" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def dosar_tesseract(locatie, dezinstalare):" & vbLf
    s = s & "    """"""v3.92: dosarul lui Tesseract din registru: InstallLocation sau dosarul lui UninstallString; '' daca nu e.""""""" & vbLf
    s = s & "    loc = (locatie or '').strip().strip('""').rstrip('\\')" & vbLf
    s = s & "    if loc:" & vbLf
    s = s & "        return loc" & vbLf
    s = s & "    text = (dezinstalare or '').strip()" & vbLf
    s = s & "    gasit = re.match(r'""([^""]+)""', text) or re.match(r'(.+?\.exe)(?:\s|$)', text, flags=re.I)" & vbLf
    s = s & "    return ntpath.dirname(gasit.group(1)) if gasit else ''" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def tesseract_din_registru():" & vbLf
    s = s & "    """"""v3.92: tesseract.exe din cheia de dezinstalare a lui Tesseract-OCR (HKCU si HKLM, 64 si 32 de biti).""""""" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        import winreg" & vbLf
    s = s & "    except ImportError:" & vbLf
    s = s & "        return []" & vbLf
    s = s & "    cai = []" & vbLf
    s = s & "    for radacina in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):" & vbLf
    s = s & "        for vedere in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):" & vbLf
    s = s & "            valori = []" & vbLf
    s = s & "            try:" & vbLf
    s = s & "                with winreg.OpenKey(radacina, TESSERACT_CHEIE, 0, winreg.KEY_READ | vedere) as cheie:" & vbLf
    s = s & "                    for nume in ('InstallLocation', 'UninstallString'):" & vbLf
    s = s & "                        try:" & vbLf
    s = s & "                            valori.append(str(winreg.QueryValueEx(cheie, nume)[0]))" & vbLf
    s = s & "                        except OSError:" & vbLf
    s = s & "                            valori.append('')" & vbLf
    s = s & "            except OSError:" & vbLf
    s = s & "                continue" & vbLf
    s = s & "            dosar = dosar_tesseract(*valori)" & vbLf
    s = s & "            if dosar:" & vbLf
    s = s & "                cai.append(ntpath.join(dosar, 'tesseract.exe'))" & vbLf
    s = s & "    return cai" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def cauta_tesseract():" & vbLf
    s = s & "    """"""Tesseract din PATH; pe Windows si din registru sau din dosarele obisnuite (v3.92: si LOCALAPPDATA). None = lipseste.""""""" & vbLf
    s = s & "    gasit = shutil.which('tesseract')" & vbLf
    s = s & "    if gasit or os.name != 'nt':" & vbLf
    s = s & "        return gasit" & vbLf
    s = s & "    for cale in tesseract_din_registru() + candidati_tesseract(os.environ):" & vbLf
    s = s & "        if os.path.isfile(cale):" & vbLf
    s = s & "            return cale" & vbLf
    s = s & "    return None" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def limbi_tesseract(executabil):" & vbLf
    s = s & "    r = ruleaza([executabil, '--list-langs'], 20)" & vbLf
    s = s & "    text = (r.stdout + b'\n' + r.stderr).decode('utf-8', 'replace')" & vbLf
    s = s & "    return {linie.strip() for linie in text.splitlines() if linie.strip()}" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def lipsuri(progres=lambda text: None):" & vbLf
    s = s & "    """"""v3.92: ce lipseste: pachetele pip (cu numele de instalare) si 'Tesseract' (lipsa sau fara limba engleza).""""""" & vbLf
    s = s & "    progres('verific pachetele Python: pypdf, Pillow, extract-msg...')" & vbLf
    s = s & "    importlib.invalidate_caches()" & vbLf
    s = s & "    lipsa = [pachet for pachet, modul in PACHETE if importlib.util.find_spec(modul) is None]" & vbLf
    s = s & "    progres('verific Tesseract OCR (cu limba engleza)...')" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        executabil = cauta_tesseract()" & vbLf
    s = s & "        if not executabil or 'eng' not in limbi_tesseract(executabil):" & vbLf
    s = s & "            lipsa.append('Tesseract')" & vbLf
    s = s & "    except Exception:" & vbLf
    s = s & "        lipsa.append('Tesseract')" & vbLf
    s = s & "    return lipsa" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def text_eroare(e):" & vbLf
    s = s & "    if isinstance(e, subprocess.TimeoutExpired):" & vbLf
    s = s & "        return 'nu a terminat in %d s' % e.timeout" & vbLf
    s = s & "    return ' '.join(str(e).split()) or type(e).__name__" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def proxy_din_raspuns(text, url):" & vbLf
    s = s & "    """"""v3.92: raspunsul lui GetSystemWebProxy().GetProxy(url): adresa proxy-ului, '' = direct, None = necunoscut.""""""" & vbLf
    s = s & "    linii = [linie.strip() for linie in (text or '').splitlines() if linie.strip()]" & vbLf
    s = s & "    if not linii:" & vbLf
    s = s & "        return None" & vbLf
    s = s & "    gazda = urllib.parse.urlsplit(linii[-1]).hostname" & vbLf
    s = s & "    if not gazda:" & vbLf
    s = s & "        return None" & vbLf
    s = s & "    if gazda.lower() == (urllib.parse.urlsplit(url).hostname or '').lower():" & vbLf
    s = s & "        return ''" & vbLf
    Parte3 = s
End Function

Private Function Parte4() As String
    Dim s As String

    s = s & "    return linii[-1].rstrip('/')" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def proxy_pentru(url):" & vbLf
    s = s & "    """"""v3.92: proxy-ul pentru url: HTTPS_PROXY, apoi setarea Windows (si scriptul PAC, prin PowerShell), apoi registrul.""""""" & vbLf
    s = s & "    for cheie in ('HTTPS_PROXY', 'https_proxy'):" & vbLf
    s = s & "        if os.environ.get(cheie):" & vbLf
    s = s & "            return os.environ[cheie]" & vbLf
    s = s & "    if os.name == 'nt':" & vbLf
    s = s & "        comanda = ""[System.Net.WebRequest]::GetSystemWebProxy().GetProxy('%s').AbsoluteUri"" % url" & vbLf
    s = s & "        try:" & vbLf
    s = s & "            r = ruleaza(['powershell', '-NoProfile', '-NonInteractive', '-Command', comanda], 30)" & vbLf
    s = s & "            gasit = proxy_din_raspuns(r.stdout.decode('utf-8', 'replace'), url)" & vbLf
    s = s & "            if gasit is not None:" & vbLf
    s = s & "                return gasit" & vbLf
    s = s & "        except Exception:" & vbLf
    s = s & "            pass" & vbLf
    s = s & "    return urllib.request.getproxies().get('https', '')" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def comanda_pip(pachet, proxy, venv=None):" & vbLf
    s = s & "    """"""v3.92: pip in Python-ul robotului, fara administrator (--user, in afara unui venv), prin proxy daca e.""""""" & vbLf
    s = s & "    if venv is None:" & vbLf
    s = s & "        venv = sys.prefix != getattr(sys, 'base_prefix', sys.prefix)" & vbLf
    s = s & "    comanda = [sys.executable, '-m', 'pip', 'install', '--disable-pip-version-check', '--no-input'," & vbLf
    s = s & "               '--no-warn-script-location', '--prefer-binary', '--timeout', '20', '--retries', '1']" & vbLf
    s = s & "    if not venv:" & vbLf
    s = s & "        comanda.append('--user')" & vbLf
    s = s & "    if proxy:" & vbLf
    s = s & "        comanda += ['--proxy', proxy]" & vbLf
    s = s & "    return comanda + [pachet]" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def motiv_pip(text):" & vbLf
    s = s & "    """"""v3.92: motivul scurt al unei instalari pip nereusite.""""""" & vbLf
    s = s & "    if re.search(r'\b407\b|Proxy Authentication Required', text or '', flags=re.I):" & vbLf
    s = s & "        return 'proxy-ul firmei cere autentificare (407)'" & vbLf
    s = s & "    linii = [' '.join(linie.split()) for linie in (text or '').splitlines() if linie.strip()]" & vbLf
    s = s & "    erori = [linie for linie in linii if linie.upper().startswith('ERROR')]" & vbLf
    s = s & "    return ((erori or linii or ['pip nu a spus de ce'])[-1])[:200]" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def instaleaza_pachet(pachet, proxy):" & vbLf
    s = s & "    r = ruleaza(comanda_pip(pachet, proxy), 180)" & vbLf
    s = s & "    if r.returncode:" & vbLf
    s = s & "        raise ValueError(motiv_pip((r.stdout + b'\n' + r.stderr).decode('utf-8', 'replace')))" & vbLf
    s = s & "    proba = ruleaza([sys.executable, '-c', 'import ' + dict(PACHETE)[pachet]], 60)" & vbLf
    s = s & "    if proba.returncode:" & vbLf
    s = s & "        raise ValueError('instalat, dar Python nu il poate incarca')" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def deschizator(proxy):" & vbLf
    s = s & "    """"""v3.92: proxy '' = direct, None = setarea implicita (variabilele de mediu / registrul).""""""" & vbLf
    s = s & "    manere = [] if proxy is None else [urllib.request.ProxyHandler({'http': proxy, 'https': proxy} if proxy else {})]" & vbLf
    s = s & "    return urllib.request.build_opener(*manere)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def descarca(url, dest, sha256, proxy, progres, limita=240):" & vbLf
    s = s & "    """"""v3.92: url -> dest, cu suma SHA-256 verificata (altfel ValueError).""""""" & vbLf
    s = s & "    suma = hashlib.sha256()" & vbLf
    s = s & "    inceput = time.monotonic()" & vbLf
    s = s & "    primit = urmator = 0" & vbLf
    s = s & "    with deschizator(proxy).open(url, timeout=30) as raspuns, open(dest, 'wb') as f:" & vbLf
    s = s & "        total = int(raspuns.headers.get('Content-Length') or 0)" & vbLf
    s = s & "        while True:" & vbLf
    s = s & "            bucata = raspuns.read(1 << 16)" & vbLf
    s = s & "            if not bucata:" & vbLf
    s = s & "                break" & vbLf
    s = s & "            f.write(bucata)" & vbLf
    s = s & "            suma.update(bucata)" & vbLf
    s = s & "            primit += len(bucata)" & vbLf
    s = s & "            if time.monotonic() - inceput > limita:" & vbLf
    s = s & "                raise ValueError('descarcarea dureaza peste %d s' % limita)" & vbLf
    s = s & "            if primit >= urmator:" & vbLf
    s = s & "                progres('descarc Tesseract OCR: %d din %d MB...' % (primit >> 20, total >> 20))" & vbLf
    s = s & "                urmator = primit + (2 << 20)" & vbLf
    s = s & "    if suma.hexdigest() != sha256.lower():" & vbLf
    s = s & "        raise ValueError('instalatorul descarcat nu are suma SHA-256 asteptata (nu l-am pornit)')" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def comanda_tesseract(instalator, dosar):" & vbLf
    s = s & "    """"""v3.92: instalatorul NSIS fara ferestre (/S); /D= sta ultimul si fara ghilimele, si cand calea are spatii.""""""" & vbLf
    s = s & "    return '""%s"" /S /D=%s' % (instalator, dosar)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def instaleaza_tesseract(proxy, progres):" & vbLf
    s = s & "    """"""v3.92: Tesseract (cu limba engleza) in LOCALAPPDATA\\Programs\\Tesseract-OCR, doar pentru utilizator." & vbLf
    s = s & "    RunAsInvoker: instalatorul nu cere drepturi de administrator (fara fereastra UAC).""""""" & vbLf
    s = s & "    local = os.environ.get('LOCALAPPDATA')" & vbLf
    s = s & "    if os.name != 'nt' or not local:" & vbLf
    s = s & "        raise ValueError('se instaleaza automat doar pe Windows')" & vbLf
    s = s & "    dosar = ntpath.join(local, 'Programs', 'Tesseract-OCR')" & vbLf
    s = s & "    lucru = tempfile.mkdtemp(prefix='RobotSAP_tesseract_')" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        instalator = os.path.join(lucru, 'tesseract-ocr-w64-setup.exe')" & vbLf
    s = s & "        progres('descarc Tesseract OCR de pe github.com...')" & vbLf
    s = s & "        descarca(TESSERACT_URL, instalator, TESSERACT_SHA256, proxy, progres)" & vbLf
    s = s & "        progres('instalez Tesseract OCR pentru utilizatorul tau (fara administrator)...')" & vbLf
    s = s & "        mediu = dict(os.environ, __COMPAT_LAYER='RunAsInvoker')" & vbLf
    s = s & "        r = ruleaza(comanda_tesseract(instalator, dosar), 240, env=mediu)" & vbLf
    s = s & "        if r.returncode:" & vbLf
    s = s & "            raise ValueError('instalatorul s-a oprit cu codul %d' % r.returncode)" & vbLf
    s = s & "    finally:" & vbLf
    s = s & "        shutil.rmtree(lucru, ignore_errors=True)" & vbLf
    s = s & "    progres('verific Tesseract OCR instalat...')" & vbLf
    s = s & "    for _ in range(30):" & vbLf
    s = s & "        executabil = cauta_tesseract()" & vbLf
    s = s & "        if executabil:" & vbLf
    s = s & "            if 'eng' not in limbi_tesseract(executabil):" & vbLf
    s = s & "                raise ValueError('instalat fara limba engleza')" & vbLf
    s = s & "            return" & vbLf
    s = s & "        time.sleep(1)" & vbLf
    s = s & "    raise ValueError('instalatorul a terminat, dar nu gasesc tesseract.exe in ' + dosar)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def ia_lacat(cale, vechime=900):" & vbLf
    s = s & "    """"""v3.92: o singura instalare odata (alt PORNESTE cat ruleaza prima). v3.93: un lacat mai vechi de 15 minute e" & vbLf
    s = s & "    uitat (instalarea se opreste singura dupa LIMITA_DEPENDINTE).""""""" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        if time.time() - os.path.getmtime(cale) > vechime:" & vbLf
    s = s & "            os.remove(cale)" & vbLf
    s = s & "    except OSError:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        os.close(os.open(cale, os.O_CREAT | os.O_EXCL | os.O_WRONLY))" & vbLf
    s = s & "        return True" & vbLf
    s = s & "    except FileExistsError:" & vbLf
    s = s & "        return False" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def scrie_atomic(cale, text):" & vbLf
    s = s & "    with open(cale + '.nou', 'w', encoding='utf-8') as f:" & vbLf
    s = s & "        f.write(text)" & vbLf
    s = s & "    os.replace(cale + '.nou', cale)" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def dosar_robot():" & vbLf
    s = s & "    """"""v3.93: %LOCALAPPDATA%\\RobotSAP (acolo pune Excel scriptul); None fara LOCALAPPDATA (nu e Windows).""""""" & vbLf
    s = s & "    local = os.environ.get('LOCALAPPDATA')" & vbLf
    s = s & "    return os.path.join(local, 'RobotSAP') if local else None" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def jurnal_instalare(text, nume='instalare.log'):" & vbLf
    s = s & "    """"""v3.93: o linie in %LOCALAPPDATA%\\RobotSAP\\instalare.log (v3.94: si ocr.log, etapele OCR-ului, fara campuri);" & vbLf
    s = s & "    ramane si daca Excel e oprit din Task Manager.""""""" & vbLf
    s = s & "    dosar = dosar_robot()" & vbLf
    s = s & "    if not dosar:" & vbLf
    s = s & "        return" & vbLf
    s = s & "    cale = os.path.join(dosar, nume)" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        os.makedirs(dosar, exist_ok=True)" & vbLf
    s = s & "        if os.path.getsize(cale) > 1 << 20:" & vbLf
    s = s & "            os.replace(cale, cale + '.vechi')" & vbLf
    s = s & "    except OSError:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        with open(cale, 'a', encoding='utf-8') as f:" & vbLf
    s = s & "            f.write('%s  [%d]  %s\n' % (time.strftime('%Y-%m-%d %H:%M:%S'), os.getpid(), ' '.join(str(text).split())))" & vbLf
    s = s & "    except OSError:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def marcheaza_dependinte(gata):" & vbLf
    s = s & "    """"""v3.93: dependinte.ok = totul e instalat pe calculatorul asta, iar Excel nu mai porneste verificarea la" & vbLf
    s = s & "    deschiderile urmatoare. Cand OCR-ul sau binder-ul gasesc ceva lipsa, il sterg: urmatorul PORNESTE verifica din nou.""""""" & vbLf
    s = s & "    dosar = dosar_robot()" & vbLf
    s = s & "    if not dosar:" & vbLf
    s = s & "        return" & vbLf
    s = s & "    cale = os.path.join(dosar, 'dependinte.ok')" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        if gata:" & vbLf
    s = s & "            os.makedirs(dosar, exist_ok=True)" & vbLf
    s = s & "            scrie_atomic(cale, 'OK\t%s\t%s\n' % (MARCAJ, time.strftime('%Y-%m-%d %H:%M:%S')))" & vbLf
    s = s & "        elif os.path.exists(cale):" & vbLf
    s = s & "            os.remove(cale)" & vbLf
    s = s & "            jurnal_instalare('lipseste ceva: am sters dependinte.ok, urmatorul PORNESTE verifica din nou')" & vbLf
    s = s & "    except OSError:" & vbLf
    s = s & "        pass" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def instaleaza_lipsuri(lipsa, progres, lacat=None, asteptare=0):" & vbLf
    s = s & "    """"""v3.92: pune pachetele si Tesseract care lipsesc -> (instalate, motive). Un esec nu le opreste pe celelalte." & vbLf
    s = s & "    v3.93: o instalare pornita mai devreme (alt Excel, o rulare oprita) e asteptata cel mult asteptare secunde, apoi" & vbLf
    s = s & "    se verifica din nou ce mai lipseste.""""""" & vbLf
    s = s & "    instalate, motive = [], []" & vbLf
    s = s & "    lacat = lacat or os.path.join(os.path.dirname(os.path.abspath(__file__)), 'instalare.lacat')" & vbLf
    s = s & "    inceput = time.monotonic()" & vbLf
    s = s & "    asteptat = False" & vbLf
    s = s & "    while not ia_lacat(lacat):" & vbLf
    s = s & "        if time.monotonic() - inceput >= asteptare:" & vbLf
    s = s & "            return instalate, ['o instalare pornita mai devreme inca ruleaza']" & vbLf
    s = s & "        progres('astept instalarea pornita mai devreme (inca lucreaza)...')" & vbLf
    s = s & "        asteptat = True" & vbLf
    s = s & "        time.sleep(3)" & vbLf
    s = s & "    LACATE.append(lacat)" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        if asteptat:" & vbLf
    s = s & "            lipsa = lipsuri(progres)                    # cea dinainte poate sa fi pus deja ce lipsea" & vbLf
    s = s & "        pachete = [pachet for pachet, _ in PACHETE if pachet in lipsa]" & vbLf
    s = s & "        proxy = None" & vbLf
    Parte4 = s
End Function

Private Function Parte5() As String
    Dim s As String

    s = s & "        if pachete:" & vbLf
    s = s & "            progres('caut proxy-ul Windows pentru pypi.org...')" & vbLf
    s = s & "            proxy = proxy_pentru(PYPI)" & vbLf
    s = s & "            progres('verific legatura la pypi.org%s...' % (' prin proxy' if proxy else ''))" & vbLf
    s = s & "            try:                                    # fara legatura, pip ar astepta pentru fiecare pachet" & vbLf
    s = s & "                deschizator(proxy).open(PYPI, timeout=15).close()" & vbLf
    s = s & "            except Exception as e:" & vbLf
    s = s & "                motive.append('pip: nu ajung la pypi.org%s (%s)' % (' prin ' + proxy if proxy else '', text_eroare(e)))" & vbLf
    s = s & "                pachete = []" & vbLf
    s = s & "        for pachet in pachete:" & vbLf
    s = s & "            progres('instalez %s (pip --user)...' % pachet)" & vbLf
    s = s & "            try:" & vbLf
    s = s & "                instaleaza_pachet(pachet, proxy)" & vbLf
    s = s & "                instalate.append(pachet)" & vbLf
    s = s & "            except Exception as e:" & vbLf
    s = s & "                motive.append('%s: %s' % (pachet, text_eroare(e)))" & vbLf
    s = s & "        if 'Tesseract' in lipsa:" & vbLf
    s = s & "            progres('caut proxy-ul Windows pentru github.com...')" & vbLf
    s = s & "            try:" & vbLf
    s = s & "                instaleaza_tesseract(proxy_pentru(TESSERACT_URL), progres)" & vbLf
    s = s & "                instalate.append('Tesseract')" & vbLf
    s = s & "            except Exception as e:" & vbLf
    s = s & "                motive.append('Tesseract: ' + text_eroare(e))" & vbLf
    s = s & "    finally:" & vbLf
    s = s & "        LACATE.remove(lacat)" & vbLf
    s = s & "        try:" & vbLf
    s = s & "            os.remove(lacat)" & vbLf
    s = s & "        except OSError:" & vbLf
    s = s & "            pass" & vbLf
    s = s & "    if asteptat:                                    # instalate de cea dinainte: nu mai lipsesc" & vbLf
    s = s & "        instalate += [nume for nume in [pachet for pachet, _ in PACHETE] + ['Tesseract'] if nume not in lipsa]" & vbLf
    s = s & "    return instalate, motive" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def mod_dependinte(rezultat, instaleaza, limita=LIMITA_DEPENDINTE):" & vbLf
    s = s & "    """"""v3.92: OK<TAB><instalate acum>  sau  LIPSA<TAB><ce lipseste><TAB><motive>  sau  EROARE<TAB><mesaj>, iesire 0 / 1." & vbLf
    s = s & "    <rezultat>.stare = ce face acum (Panoul il arata cat asteapta). v3.93: pornit de Excel in fundal; fiecare etapa" & vbLf
    s = s & "    intra si in instalare.log, iar dupa limita secunde se opreste singur. Totul gata -> dependinte.ok.""""""" & vbLf
    s = s & "    jurnal_instalare('pornesc %s (Python %s)' % ('verificarea si instalarea' if instaleaza else 'verificarea'," & vbLf
    s = s & "                                                 sys.version.split()[0]))" & vbLf
    s = s & "    progres, termina, ceas = paznic(rezultat, limita, 'instalarea automata nu a terminat in %d s (ramas la: %s)'," & vbLf
    s = s & "                                    jurnal_instalare)" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        lipsa = lipsuri(progres)" & vbLf
    s = s & "        if lipsa:" & vbLf
    s = s & "            jurnal_instalare('lipsesc: ' + ', '.join(lipsa))" & vbLf
    s = s & "        instalate, motive = instaleaza_lipsuri(lipsa, progres, asteptare=300) if lipsa and instaleaza else ([], [])" & vbLf
    s = s & "        ramase = [nume for nume in lipsa if nume not in instalate]" & vbLf
    s = s & "        if instalate:" & vbLf
    s = s & "            jurnal_instalare('instalat: ' + ', '.join(instalate))" & vbLf
    s = s & "        if ramase:" & vbLf
    s = s & "            rand = ('LIPSA', ', '.join(ramase), '; '.join(motive))" & vbLf
    s = s & "        else:" & vbLf
    s = s & "            rand = ('OK', ', '.join(nume for nume in instalate if nume in lipsa))" & vbLf
    s = s & "    except Exception as e:" & vbLf
    s = s & "        rand = ('EROARE', text_eroare(e))" & vbLf
    s = s & "    ceas.cancel()" & vbLf
    s = s & "    marcheaza_dependinte(rand[0] == 'OK')" & vbLf
    s = s & "    if not termina(rand):" & vbLf
    s = s & "        time.sleep(5)                                   # ceasul tocmai scrie EROARE si opreste procesul" & vbLf
    s = s & "    return 0 if rand[0] == 'OK' else 1" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def moduri(argv):" & vbLf
    s = s & "    """"""verifica / final / uneste / mediu; None daca argv nu e unul dintre ele (modul binder).""""""" & vbLf
    s = s & "    if len(argv) < 2 or argv[1] not in ('verifica', 'final', 'uneste', 'mediu'):" & vbLf
    s = s & "        return None" & vbLf
    s = s & "    m = argv[1]" & vbLf
    s = s & "    if m == 'mediu':" & vbLf
    s = s & "        return mod_mediu()" & vbLf
    s = s & "    if (m == 'verifica' and len(argv) != 4) or (m == 'final' and len(argv) != 5) or (m == 'uneste' and len(argv) < 4):" & vbLf
    s = s & "        print(__doc__)" & vbLf
    s = s & "        return 2" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        if m == 'verifica':" & vbLf
    s = s & "            gasit = mod_verifica(argv[2], argv[3])" & vbLf
    s = s & "            print('OK' if gasit else 'NU')" & vbLf
    s = s & "            return 0 if gasit else 1" & vbLf
    s = s & "        if m == 'final':" & vbLf
    s = s & "            print('OK\t%s\t%d' % (argv[4], mod_final(argv[2], argv[3], argv[4])))" & vbLf
    s = s & "        else:" & vbLf
    s = s & "            print('OK\t%s\t%d' % (argv[2], mod_uneste(argv[2], argv[3:])))" & vbLf
    s = s & "        return 0" & vbLf
    s = s & "    except Exception as e:" & vbLf
    s = s & "        print('EROARE\t%s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' ')))" & vbLf
    s = s & "        return 2 if m == 'verifica' else 1" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "def main(argv):" & vbLf
    s = s & "    if len(argv) == 4 and argv[1] == 'ocr_ep1':" & vbLf
    s = s & "        return mod_ocr_ep1(argv[2], argv[3])" & vbLf
    s = s & "    if len(argv) in (3, 4) and argv[1] == 'dependinte':" & vbLf
    s = s & "        return mod_dependinte(argv[2], argv[3:] == ['instaleaza'])" & vbLf
    s = s & "    cod = moduri(argv)" & vbLf
    s = s & "    if cod is not None:" & vbLf
    s = s & "        return cod" & vbLf
    s = s & "    if len(argv) != 3:" & vbLf
    s = s & "        print(__doc__)" & vbLf
    s = s & "        return 2" & vbLf
    s = s & "    lucru, tinta = argv[1], argv[2]" & vbLf
    s = s & "    rezultat = os.path.join(lucru, 'rezultat.txt')" & vbLf
    s = s & "    try:" & vbLf
    s = s & "        from pypdf import PdfReader, PdfWriter" & vbLf
    s = s & "        note = []" & vbLf
    s = s & "        cai = ordine(lucru, note, tichet_din_tinta(tinta))" & vbLf
    s = s & "        if not cai:" & vbLf
    s = s & "            raise ValueError('nimic de pus in binder (niciun PDF si niciun Excel tiparit)')" & vbLf
    s = s & "        w = PdfWriter()" & vbLf
    s = s & "        for c in cai:" & vbLf
    s = s & "            for pg in PdfReader(c).pages:" & vbLf
    s = s & "                w.add_page(pg)" & vbLf
    s = s & "        os.makedirs(tinta, exist_ok=True)           # alte fisiere din dosar (binder-ul final, ale tale) raman" & vbLf
    s = s & "        binder = os.path.join(tinta, 'Binder1.pdf')" & vbLf
    s = s & "        nou = binder + '.nou'" & vbLf
    s = s & "        with open(nou, 'wb') as h:" & vbLf
    s = s & "            w.write(h)" & vbLf
    s = s & "        os.replace(nou, binder)" & vbLf
    s = s & "        linie = 'OK\t%s\t%d\t%s' % (binder, len(w.pages), '; '.join(note))" & vbLf
    s = s & "        cod = 0" & vbLf
    s = s & "    except Exception as e:" & vbLf
    s = s & "        linie = 'EROARE\t%s: %s' % (type(e).__name__, str(e).replace('\t', ' ').replace('\n', ' '))" & vbLf
    s = s & "        cod = 1" & vbLf
    s = s & "    with open(rezultat, 'w', encoding='utf-8') as h:" & vbLf
    s = s & "        h.write(linie)" & vbLf
    s = s & "    print(linie)" & vbLf
    s = s & "    return cod" & vbLf
    s = s & "" & vbLf
    s = s & "" & vbLf
    s = s & "if __name__ == '__main__':" & vbLf
    s = s & "    sys.exit(main(sys.argv))" & vbLf
    Parte5 = s
End Function
