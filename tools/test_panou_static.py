"""Verificari statice pentru Panoul "Pupitru" (doar Python, fara LibreOffice): culorile din Tema.bas fata de spec
(docs/superpowers/specs/2026-11-19-panou-pupitru-design.md, sectiunea 6.3), regulile pentru codul care ruleaza in
timpul unei rulari (fara focus, fara rearanjare) si modulele noi doar ASCII.
    python3 tools/test_panou_static.py
"""
import os, re, sys

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(os.path.dirname(AICI), 'vba')


def sursa(fisier):
    cale = os.path.join(VBA, fisier)
    if not os.path.exists(cale):
        return ''
    return open(cale, encoding='latin-1').read()


def corp(fisier, procedura):
    """Corpul procedurii (de la Sub/Function pana la End Sub/End Function), fara comentarii; '' daca lipseste."""
    text = sursa(fisier)
    m = re.search(r'^(?:Public |Private )?(Sub|Function) %s\b.*?^End (Sub|Function)' % re.escape(procedura), text,
                  re.M | re.S | re.I)
    if not m:
        return ''
    return '\n'.join(l.split("'", 1)[0] if '"' not in l else l for l in m.group(0).splitlines())


SPEC = {'PP_FUNDAL': (14, 17, 22), 'PP_CARD': (22, 27, 34), 'PP_CAMP': (31, 38, 48), 'PP_LINIE': (42, 50, 61),
        'PP_BARA': (24, 35, 58), 'PP_TEXT': (230, 234, 240), 'PP_TEXT2': (163, 173, 187), 'PP_ESTOMPAT': (107, 118, 133),
        'PP_ACCENT': (76, 141, 255), 'PP_ALES_FUNDAL': (28, 46, 77), 'PP_ALES_TEXT': (157, 192, 255),
        'PP_TEST': (35, 134, 54), 'PP_GATA_TEXT': (86, 211, 100), 'PP_REAL': (242, 166, 13), 'PP_REAL_PE': (27, 19, 0),
        'PP_REAL_FUNDAL': (46, 35, 16), 'PP_REAL_TEXT': (245, 185, 66), 'PP_STOP': (218, 54, 51),
        'PP_EROARE_TEXT': (255, 123, 114), 'PP_EROARE_FUNDAL': (45, 23, 23)}


def culori_ca_in_spec():
    tema = sursa('Tema.bas')
    gasite = {}
    for m in re.finditer(r'^Public Const (PP_\w+) As Long = (\d+)\s*\'\s*(\d+),\s*(\d+),\s*(\d+)', tema, re.M):
        gasite[m.group(1)] = (int(m.group(2)), tuple(int(m.group(i)) for i in (3, 4, 5)))
    rele = [n for n, (r, g, b) in SPEC.items()
            if n not in gasite or gasite[n][0] != r + g * 256 + b * 65536 or gasite[n][1] != (r, g, b)]
    return not rele, rele


def aranjarea_nu_ruleaza_in_rulare():
    c = corp('Pupitru.bas', 'Aranjeaza')
    linii = [l.strip() for l in c.splitlines()[1:]
             if l.strip() and not re.match(r'(Dim|Static|Const)\b', l.strip(), re.I)]
    return bool(linii) and linii[0] == 'If Flux.InRulare Then Exit Sub', linii[:1]


def module_ascii():
    rele = []
    for f in ('Pupitru.bas', 'PanouAranjare.bas', 'Fereastra.bas'):
        cale = os.path.join(VBA, f)
        if not os.path.exists(cale) or any(b >= 128 for b in open(cale, 'rb').read()):
            rele.append(f)
    return not rele, rele


INTERZISE_IN_RULARE = ('.Activate', '.Select', 'MsgBox', 'InputBox', 'DoEvents', 'Aranjeaza')
CAI_DE_RULARE = [('Interfata.bas', 'Stare'), ('Interfata.bas', 'StareFinala'), ('Interfata.bas', 'NumaratoarePasCuPas'),
                 ('Interfata.bas', 'EtichetaPasCuPas'), ('Pupitru.bas', 'RedaStare'), ('Pupitru.bas', 'Seteaza'),
                 ('Interfata.bas', 'InceputRulare'), ('Interfata.bas', 'Progres'), ('Interfata.bas', 'Asteptare'),
                 ('Interfata.bas', 'MarcheazaOprireVoita')]
# StareFinala se cheama dupa ce Flux a pus mRuleaza = False: rularea s-a terminat, Panoul se poate aseza din nou
# (Pupitru.Aranjeaza oricum nu face nimic cat Flux.InRulare e adevarat).
PERMISE = {('Interfata.bas', 'StareFinala'): ('Aranjeaza',)}


def cai_de_rulare_fara_focus():
    """Ce cheama robotul in timpul rularii nu ia focusul (SAP ar pierde tastele) si nu rearanjeaza Panoul."""
    rele = []
    for f, p in CAI_DE_RULARE:
        c = corp(f, p)
        if not c:
            rele.append('%s.%s lipseste' % (f, p))
        rele += ['%s.%s: %s' % (f, p, x) for x in INTERZISE_IN_RULARE
                 if x.lower() in c.lower() and x not in PERMISE.get((f, p), ())]
    return not rele, rele


def asteptare_rara():
    """In SapNavigare.AsteaptaFereastra (bucla la 50 ms), Interfata.Asteptare se cheama doar cand s-a schimbat secunda."""
    c = corp('SapNavigare.bas', 'AsteaptaFereastra')
    linii = c.splitlines()
    idx = [i for i, l in enumerate(linii) if 'Interfata.Asteptare' in l]
    if not idx:
        return False, ['Interfata.Asteptare nu e chemata in AsteaptaFereastra']
    rele = []
    for i in idx:
        conditie = linii[i] if re.match(r'\s*If\b.*\bThen\s+Interfata\.Asteptare', linii[i]) else None
        j = i - 1
        while conditie is None and j >= 0:
            if re.match(r'\s*If\b.*\bThen\s*$', linii[j]):
                conditie = linii[j]
            j -= 1
        if not conditie or not re.search(r'Int\(Cronometru\(\) - t0\)\s*<>', conditie):
            rele.append('linia %d: fara If pe secunda schimbata' % (i + 1))
    return not rele, rele


def oprirea_si_progresul_in_flux():
    """Flux raporteaza inceputul (InceputRulare), progresul pe pas (Progres), oprirea voita si pasul la oprire."""
    flux = sursa('Flux.bas')
    rele = [x for x in ('Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, 1), total',
                        'Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, r + 1), total, k',
                        'Interfata.Progres k, total', 'Interfata.MarcheazaOprireVoita nrPas',
                        'Private Function ListaBlocuriDeRulat(') if x not in flux]
    if not re.search(r'Interfata\.StareFinala "Oprit la " & pas & ": " & descr, False, nrPas', flux):
        rele.append('StareFinala la eroare fara nrPas')
    if 'Public Function PasOprit(ByVal ws As Worksheet) As Long' not in open(
            os.path.join(AICI, 'EditorPasi.tmpl'), encoding='latin-1').read():
        rele.append('EditorPasi.PasOprit lipseste')
    return not rele, rele


def licenta_se_scoate():
    """tools/strip_licenta.py (varianta fara licenta) gaseste ce are de scos si nu lasa apeluri catre Licenta."""
    import shutil, subprocess, tempfile
    tmp = tempfile.mkdtemp(prefix='test_panou_static_')
    try:
        copie = os.path.join(tmp, 'vba')
        shutil.copytree(VBA, copie)
        r = subprocess.run([sys.executable, os.path.join(AICI, 'strip_licenta.py'), copie], capture_output=True, text=True)
        rele = [] if r.returncode == 0 else ['strip_licenta: ' + (r.stdout + r.stderr).strip()[-200:]]
        for f in ('Interfata.bas', 'ThisWorkbook.cls', 'Flux.bas'):
            if 'Licenta.' in open(os.path.join(copie, f), encoding='latin-1').read():
                rele.append(f + ' contine inca Licenta.')
        # build_fara_licenta.sh face apoi lint pe sursele scurtate (scrie un .xlsm livrat, deci nu-l rulam aici)
        r = subprocess.run([sys.executable, os.path.join(AICI, 'vbalint.py'), copie], capture_output=True, text=True)
        if r.returncode != 0:
            rele.append('lint pe varianta fara licenta: ' + (r.stdout + r.stderr).strip()[-200:])
        return not rele, rele
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def concentrare_se_restaureaza():
    """Modul concentrare (ribbon strans, fara bara de formule) se desface la plecarea de pe Panou, la
    dezactivarea ferestrei, la inchidere si, dupa un crash, la deschidere; doar Fereastra.bas le schimba."""
    rele = []
    deschide = corp('ThisWorkbook.cls', 'Workbook_Open')
    if 'Fereastra.RestaureazaDupaCrash' not in deschide or 'Interfata.Asigura' not in deschide or \
            deschide.index('Fereastra.RestaureazaDupaCrash') > deschide.index('Interfata.Asigura'):
        rele.append('Workbook_Open: Fereastra.RestaureazaDupaCrash inainte de Interfata.Asigura')
    for ev in ('Workbook_SheetDeactivate', 'Workbook_WindowDeactivate', 'Workbook_BeforeClose'):
        if 'Fereastra.ConcentrareRestaureaza' not in corp('ThisWorkbook.cls', ev):
            rele.append(ev + ' fara Fereastra.ConcentrareRestaureaza')
    for f in sorted(os.listdir(VBA)):
        if f.endswith(('.bas', '.cls')) and f != 'Fereastra.bas':
            text = sursa(f)
            rele += ['%s: %s' % (f, x) for x in ('DisplayFormulaBar = False', '"MinimizeRibbon"') if x in text]
    for p in ('ConcentrareAplica', 'ConcentrareRestaureaza', 'RestaureazaDupaCrash', 'ConcentrareActiva'):
        if not corp('Fereastra.bas', p):
            rele.append('Fereastra.%s lipseste' % p)
    return not rele, rele


def supraveghere_marime():
    """La Snap pe un sfert Excel nu trimite Workbook_WindowResize (proba v3.41): cat Panoul e activ, o verificare la 1 s
    (Application.OnTime) il rearanjeaza; se opreste la plecarea de pe Panou si la inchidere (altfel Excel redeschide
    fisierul ca sa ruleze macro-ul programat); in rulare nu face nimic."""
    rele = []
    for p in ('PornesteSupraveghere', 'OpresteSupraveghere', 'VerificaMarime'):
        if not corp('Fereastra.bas', p):
            rele.append('Fereastra.%s lipseste' % p)
    if 'Flux.InRulare' not in corp('Fereastra.bas', 'VerificaMarime'):
        rele.append('VerificaMarime fara garda Flux.InRulare')
    if 'Application.OnTime' not in corp('Fereastra.bas', 'OpresteSupraveghere'):
        rele.append('OpresteSupraveghere nu anuleaza macro-ul programat')
    for ev in ('Workbook_BeforeClose', 'Workbook_WindowDeactivate', 'Workbook_SheetDeactivate'):
        if 'Fereastra.OpresteSupraveghere' not in corp('ThisWorkbook.cls', ev):
            rele.append(ev + ' fara Fereastra.OpresteSupraveghere')
    for ev in ('Workbook_SheetActivate', 'Workbook_WindowActivate'):
        if 'Fereastra.PornesteSupraveghere' not in corp('ThisWorkbook.cls', ev):
            rele.append(ev + ' fara Fereastra.PornesteSupraveghere')
    if 'Fereastra.PornesteSupraveghere' not in corp('Interfata.bas', 'Asigura'):
        rele.append('Interfata.Asigura fara Fereastra.PornesteSupraveghere')
    return not rele, rele


def concentrare_nu_se_schimba_in_rulare():
    """In rulare Flux trece singur pe foaia de pasi si inapoi, iar exporturile SAP se deschid in acest Excel: modul
    concentrare nu se desface atunci (Panoul e asezat pentru zona mare si nu se rearanjeaza in rulare)."""
    rele = []
    for f, p in (('ThisWorkbook.cls', 'Workbook_SheetDeactivate'), ('ThisWorkbook.cls', 'Workbook_WindowDeactivate'),
                 ('Interfata.bas', 'ComutaConcentrare')):
        c = corp(f, p)
        if 'If Flux.InRulare Then Exit Sub' not in c:
            rele.append('%s fara garda Flux.InRulare' % p)
        elif 'Concentrare' in c.split('If Flux.InRulare Then Exit Sub')[0].split('\n', 1)[-1]:
            rele.append('%s: garda dupa schimbarea modului' % p)
    return not rele, rele


def concentrare_din_registru():
    """Starea de dinainte (ribbon, bara de formule) se ia din registru, nu doar din variabilele modulului: dupa o
    resetare VBA (End la o eroare) restaurarea o gaseste si aplicarea nu o suprascrie cu starea deja schimbata."""
    rele = []
    ap = corp('Fereastra.bas', 'ConcentrareAplica')
    if 'GetSetting' not in ap or ap.index('GetSetting') > ap.index('InaltimeRibbon()'):
        rele.append('ConcentrareAplica nu citeste intai registrul')
    if 'GetSetting' not in corp('Fereastra.bas', 'ConcentrareRestaureaza'):
        rele.append('ConcentrareRestaureaza nu restaureaza din registru')
    return not rele, rele


def butoane_cu_tratare_erori():
    """Butoanele care rearanjeaza Panoul au propria tratare a erorilor (altfel: dialogul VBA brut, iar End reseteaza)."""
    rele = [p for p in ('ComutaConfigurare', 'ComutaConcentrare', 'CereOprireDupaPas', 'CereTichetAles')
            if 'On Error GoTo' not in corp('Interfata.bas', p)]
    return not rele, rele


def tichet_ales_rearanjeaza():
    """Dupa ce scrii numarul, butonul Ales isi schimba latimea: Actualizeaza (rearanjeaza), nu doar Reda."""
    c = corp('Interfata.bas', 'CereTichetAles')
    return 'Actualizeaza' in c and 'Pupitru.Reda' not in c, c[-200:]


def proba_tichet_scrie_eroarea_in_log():
    """Proba tichet ales: o eroare ajunge si in Log, nu doar in MsgBox (spec: proba scrie in Log)."""
    c = corp('Tichete.bas', 'ProbaTichetAles')
    esec = c.split('Esec:')[-1] if 'Esec:' in c else ''
    return 'Jurnal.Scrie' in esec, esec[:200]


def sablon_mobil_muta_campurile():
    """Sabloanele MOBIL (v3.46): recunoasterea primeste marcajul, iar campurile se citesc cu DecalajCamp."""
    caut = corp('Sabloane.bas', 'CautaSablon')
    cit = corp('Sabloane.bas', 'CitesteCampuri')
    rele = [x for x, ok in (('ComparaEtichete cu marcajul MOBIL', 'SABLON_MOBIL' in caut),
                            ('CitesteCampuri cu DecalajCamp', 'DecalajCamp' in cit)) if not ok]
    return not rele, rele


def mod_real_fara_intrebare():
    """v3.46 / v3.58: trecerea pe Real, PORNESTE (REAL) si sfarsitul rularii nu mai cer confirmare / MsgBox;
    OPRESTE dupa o oprire (de ex. la pasul 2) reseteaza starea la Pregatit ca sa incepi cu alt tichet."""
    c = corp('Interfata.bas', 'ModReal')
    rf = corp('Flux.bas', 'RuleazaFlux')
    op = corp('Interfata.bas', 'OpresteRobot')
    cur = corp('Interfata.bas', 'CurataOprirePentruTichetNou')
    rb = corp('Pupitru.bas', 'RedaButoane')
    rele = []
    if not c or 'MsgBox' in c:
        rele.append('ModReal cu MsgBox')
    if 'Rulare REALA' in rf or 'MsgBox mesajFinal' in rf:
        rele.append('RuleazaFlux: MsgBox la PORNESTE (REAL) sau la sfarsitul rularii')
    if 'ReseteazaStareOprita' not in op or 'Robotul nu ruleaza acum' in op:
        rele.append('OpresteRobot nu reseteaza starea oprita')
    if 'Flux.ReseteazaRulareOprita' not in cur or '"pregatit"' not in cur:
        rele.append('CurataOprirePentruTichetNou lipseste sau nu revine la pregatit')
    if 'stare = "ruleaza" Or stare = "oprit"' not in rb:
        rele.append('RedaButoane: pp_opreste nu e activ in starea oprit')
    ca = corp('Interfata.bas', 'CereTichetAles')
    if 'ListaTicheteCurata' not in ca or 'AsteaptaIntreTichete PauzaIntreTichete(),' not in rf or 'AfiseazaRaportLista' not in rf:
        rele.append('Lista tichete: CereTichetAles / AsteaptaIntreTichete PauzaIntreTichete() / AfiseazaRaportLista')
    return not rele, rele


def valori_implicite_v346():
    """v3.46: ConfirmaFactura NU, ConfirmaTichet NU, ModProcesare TICHETE in catalogul Config."""
    t = sursa('Setari.bas')
    rele = [k for k, v in (('ConfirmaFactura', 'NU'), ('ConfirmaTichet', 'NU'), ('ModProcesare', 'TICHETE'))
            if not re.search(r'"%s", "%s"' % (k, v), t)]
    construit = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'livrabile', 'Robot SAP v3.xlsm')
    if os.path.exists(construit):                 # build-ul nu le suprascrie cu valorile vechi din v2
        import openpyxl
        cfg = {r[0]: r[1] for r in openpyxl.load_workbook(construit, read_only=True)['Config'].iter_rows(values_only=True) if r}
        rele += ['construit:' + k for k, v in (('ConfirmaFactura', 'NU'), ('ConfirmaTichet', 'NU'), ('ModProcesare', 'TICHETE'))
                 if cfg.get(k) != v]
    return not rele, rele


def sistem_activ_gol():
    """v3.46: SistemActiv gol pana alege formularul: Setari foloseste intern primul sistem (ProfilGol), Tichete il
    goleste la PORNESTE (nu la Continua), Panoul arata "-", fisierul construit il are gol."""
    rele = []
    if 'mProfilGol = (Len(mProfil) > 0)' not in sursa('Setari.bas') or 'Public Function ProfilGol' not in sursa('Setari.bas'):
        rele.append('Setari.ProfilGol')
    f = corp('Flux.bas', 'RuleazaFlux')
    m = re.search(r'If EditorPasi.ModTichete\(\) And mDeLa = 0 Then(.*?)\n    End If', f, re.S)
    if not m or 'CfgSet "SistemActiv", ""' not in m.group(1):
        rele.append('Flux goleste SistemActiv in Tichete')
    if 'ProfilGol' not in corp('Pupitru.bas', 'EtichetaSistem'):
        rele.append('Pupitru.EtichetaSistem')
    construit = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'livrabile', 'Robot SAP v3.xlsm')
    if os.path.exists(construit):
        import openpyxl
        cfg = {r[0]: r[1] for r in openpyxl.load_workbook(construit, read_only=True)['Config'].iter_rows(values_only=True) if r}
        if cfg.get('SistemActiv') not in (None, ''):
            rele.append('construit: SistemActiv=%r' % cfg.get('SistemActiv'))
    return not rele, rele


def sistemul_ales_se_scrie_si_cand_e_gol():
    """v3.46: cu SistemActiv gol, ProfilActiv() da primul sistem (S4); locurile care scriu sistemul doar cand
    difera de cel activ trebuie sa-l scrie si cand e gol (altfel S4 nu apare niciodata ales)."""
    locuri = [('Interfata.bas', 'AlegeSistem', 1), ('Interfata.bas', 'SistemDupaFisierNou', 1),
              ('Sabloane.bas', 'PregatesteRulare', 2), ('Flux.bas', 'RuleazaFlux', 1), ('Flux.bas', 'FormularDescarcat', 1)]
    rele = ['%s.%s' % (f, p) for f, p, n in locuri if corp(f, p).count('ProfilGol') < n]
    for f, p in (('Flux.bas', 'FormularDescarcat'), ('Sabloane.bas', 'PregatesteRulare')):
        if 'leaga-l de sistem' not in corp(f, p):
            rele.append(p + ': mesajul spune ce ai de facut')
    return not rele, rele


def binder_spares_legat():
    """v3.47: binder-ul Spares - nu opreste rularea, Excel deschis cu macro-urile oprite, legat in Flux, Config, meniu."""
    rele = []
    fb, rd, xl = corp('Binder.bas', 'FaBinder'), corp('Binder.bas', 'DosarTichet'), corp('Binder.bas', 'ExcelInPdf')
    ps, rs, dc = corp('Binder.bas', 'PuneSetari'), corp('Binder.bas', 'RefaSetari'), corp('Binder.bas', 'DeschideCitire')
    if 'On Error GoTo' not in fb or 'BINDER' not in fb:
        rele.append('FaBinder: tratare erori + BINDER in Log')
    if not re.search(r'AutomationSecurity = (3|MACRO_OPRITE)\b', ps) or 'MACRO_OPRITE As Long = 3' not in sursa('Binder.bas') or \
            'AutomationSecurity = mSec' not in rs or 'ReadOnly:=True' not in dc:
        rele.append('PuneSetari / RefaSetari / DeschideCitire: doar citire, macro-uri oprite, puse la loc')
    for proc in ('ExcelInPdf', 'FormularInPdf', 'TabelInPdf', 'CapturaIntercompanyInPdf'):
        c = corp('Binder.bas', proc)
        if not ('PuneSetari' in c and 'DeschideCitire(' in c and re.search(r'(?s)(Gata|Curata):.*RefaSetari', c)):
            rele.append(proc + ': deschis cu DeschideCitire, setarile puse la loc si la eroare')
    fd = corp('Flux.bas', 'FormularDescarcat')
    if 'EsteSparesEp1(sistem)' not in fd or fd.count('Binder.FaBinder') != 1:
        rele.append('FormularDescarcat: binder o singura data, doar la Spares pe EP1 (v3.54)')
    it = corp('Flux.bas', 'InchideTichetul')
    k, m = it.find('Ep1.AtaseazaPdfuri'), it.find('If mDryRun Then')
    if k < 0 or k < m:
        rele.append('InchideTichetul: atasarea PDF-urilor doar dupa ramura de Test')
    t = sursa('Setari.bas')
    if '"Dosar3rdPartyHCGB"' not in t or '"BinderSpares", "DA"' not in t:
        rele.append('Config Dosar3rdPartyHCGB / BinderSpares')
    if 'Dosar 3rdPartyHCGB...|Binder.AlegeDosarSpares' not in corp('Interfata.bas', 'MeniuUnelte'):
        rele.append('meniul: Dosar 3rdPartyHCGB')
    # nume cu caractere din afara paginii de cod Windows (de ex. pound in titlu): FileSystemObject / ADODB, nu Dir$ / Open / Name
    da = corp('Tichete.bas', 'DescarcaToateAtasamentele')
    if 'ADODB.Stream' not in da or 'For Binary' in da or 'Dir$(' in da:
        rele.append('DescarcaToateAtasamentele: Unicode (ADODB.Stream, FileExists)')
    if 'Dir$(' in rd or 'GetAttr' in rd or 'SubFolders' not in rd:
        rele.append('DosarTichet: Unicode (FileSystemObject)')
    if 'Dir$(' in xl or 'GetFolder' not in xl:
        rele.append('ExcelInPdf: lista fisierelor prin FileSystemObject')
    if 'Password:=' not in dc or 'IgnoreReadOnlyRecommended:=True' not in dc:
        rele.append('ExcelInPdf: un Excel cu parola nu cere parola (robotul nu sta)')
    if 'StergeDosar lucru' not in fb.split('Esec:')[-1]:
        rele.append('FaBinder: dosarul temporar sters si la eroare')
    return not rele, rele


def tichet_ales_nu_in_rulare():
    """Randul Tichet (v3.46) nu schimba nimic cat ruleaza robotul."""
    rele = [p for p in ('CereTichetAles', 'TichetPrimul')
            if 'If Flux.InRulare Then Exit Sub' not in corp('Interfata.bas', p)]
    return not rele, rele


def etichete_segmente_la_locul_lor():
    """Cand rularea are mai multe segmente decat s-au desenat, etichetele noi primesc si randul (Top, Height) si marimea."""
    c = corp('Pupitru.bas', 'AsazaSegmente')
    rele = [x for x in ('et.Top', 'et.Height', 'Font.Size') if x not in c]
    return not rele, rele



# ---- EP1 Spares (v3.48): valorile {LUNA}, {COD_TVA}, {TEXT_SPARES} ----
def valori_ep1_rezolvate():
    """Rezolva inlocuieste valorile noi; textul de corespondenta merge in clipboard cu CRLF (randuri in editorul SAP)."""
    c = corp('Flux.bas', 'Rezolva')
    rele = [x for x in ('"{LUNA}"', 'Format$(Month(Date), "00")', '"{COD_TVA}"', 'CodTvaRulare()', '"{TEXT_SPARES}"',
                        'Sabloane.TextSparesFormular()', 'vbCr, vbCrLf') if x not in c]
    return not rele, rele


def cod_tva_inainte_de_sap():
    """Codul de TVA se stabileste in verificarea formularului (inainte de SAP): necunoscut -> oprire, 0% -> A4/A0 intrebat o data."""
    v = corp('Flux.bas', 'VerificaFormular')
    c = corp('Flux.bas', 'CodTvaRulare')
    rele = [x for x in ('"{COD_TVA}"', 'CodTvaRulare') if x not in v]
    rele += ['CodTvaRulare: ' + x for x in ('Sabloane.CodTvaFormular()', 'Err.Raise ERR_CONFIG', 'InputBox', '"A4"', '"A0"',
                                            'mCodTva =') if x not in c]
    if not re.search(r'^\s*mCodTva = ""', sursa('Flux.bas'), re.M):
        rele.append('mCodTva nu se goleste la pornirea rularii')
    return not rele, rele


def sabloane_text_spares():
    """Formularul Spares da textul de corespondenta (produsele [1]-[10] cu Description) si codul de TVA (VAT / Net)."""
    t = corp('Sabloane.bas', 'TextSparesFormular')
    c = corp('Sabloane.bas', 'CodTvaFormular')
    rele = ['TextSparesFormular: ' + x for x in ('To 10', '"Description [', '"Part No. [', '"Quantity [', '"Totals [',
                                                 '"Contact Name at Company"', '"Purchase Order Number"', '"General Text"',
                                                 '"Freight"', '"Packing"', '"Currency"', 'Ep1Logica.TextSpares(') if x not in t]
    rele += ['CodTvaFormular: ' + x for x in ('"VAT"', '"Net"', 'Ep1Logica.CodTva(') if x not in c]
    if not corp('Sabloane.bas', 'ValoareFormular'):
        rele.append('lipseste Sabloane.ValoareFormular')
    return not rele, rele


def editor_stie_valorile_ep1():
    """Ajutorul din foaia de pasi listeaza valorile noi."""
    t = open(os.path.join(AICI, 'EditorPasi.tmpl'), encoding='latin-1').read()
    linie = next((l for l in t.splitlines() if 'In Valoare poti folosi' in l), '')
    rele = [x for x in ('{LUNA}', '{COD_TVA}', '{TEXT_SPARES}') if x not in linie]
    return not rele, rele



# ---- EP1 Spares (v3.48): actiunile CREDIT_LIMIT, FACTURA_MAIL, BINDER_FINAL ----
def _caz(corpul, actiune):
    """Textul unui Case "ACTIUNE" dintr-un Select (pana la urmatorul Case la acelasi nivel)."""
    m = re.search(r'^(\s*)Case "%s"\s*$(.*?)(?=^\1Case |^\1End Select)' % actiune, corpul, re.M | re.S)
    return m.group(2) if m else ''


def actiuni_ep1_in_flux():
    """Fiecare actiune noua: in lista ACTIUNI, verificata in editor (Fereastra -) si tratata in ExecutaPas."""
    t = open(os.path.join(AICI, 'EditorPasi.tmpl'), encoding='latin-1').read()
    lista = re.search(r'Public Const ACTIUNI As String = "([^"]*)"', t).group(1).split(',')
    ex = corp('Flux.bas', 'ExecutaPas')
    rele = []
    for a in ('CREDIT_LIMIT', 'FACTURA_MAIL', 'BINDER_FINAL'):
        if a not in lista:
            rele.append('ACTIUNI fara ' + a)
        if not re.search(r'Case [^\n]*"%s"' % a, t):
            rele.append('editorul nu verifica ' + a)
        if not _caz(ex, a):
            rele.append('ExecutaPas nu trateaza ' + a)
    return not rele, rele


def credit_limit_fara_enter_pe_ecran():
    """CREDIT_LIMIT nu apasa ENTER pe ecranul SAP (ar trece peste avertizare): F3, iar ENTER doar in popup-ul Exit Editing;
    in Flux: tichetul pe Awaiting Info (doar in Real), rand in Rezultate, oprire."""
    c = corp('Ep1.bas', 'CreditLimit')
    rele = [x for x in ('"F3"', '"Exit Editing"', '"SAP Easy Access"') if x not in c]
    rele += ['ENTER in afara popup-ului: ' + l.strip() for l in c.splitlines()
             if re.search(r'(ApasaTaste|Trimite\w*)\s+"[^"]*ENTER', l) and not re.search(r'ApasaTaste\s+"ENTER",\s*hp\b', l)]
    f = _caz(corp('Flux.bas', 'ExecutaPas'), 'CREDIT_LIMIT')
    rele += ['Flux: ' + x for x in ('Ep1.CreditLimit', 'AwaitingInfoSigur(', 'Amount not approved yet. Waiting for approval',
                                    'mDryRun', 'ScrieRezultatSigur', 'ERR_OPRIRE') if x not in f]
    if 'Tichete.AwaitingInfo' not in corp('Flux.bas', 'AwaitingInfoSigur'):
        rele.append('AwaitingInfoSigur nu cheama Tichete.AwaitingInfo')
    i_dry, i_rez = f.find('If mDryRun Then'), f.find('ScrieRezultatSigur')
    if not (0 <= i_dry < i_rez):
        rele.append('Flux: randul CREDIT LIMIT in Rezultate doar in Real')
    return not rele, rele


def factura_din_outlook():
    """FACTURA_MAIL: Inbox-ul Outlook, mailul OMS cu EP1*.pdf, numarul verificat de Python, obiectele Outlook eliberate."""
    c = corp('Ep1.bas', 'FacturaDinMail')
    rele = [x for x in ('Outlook.Application', 'GetDefaultFolder(OL_INBOX)', 'EXPEDITOR', 'SUBIECT', 'SaveAsFile', '"verifica ',
                        'Tastatura.VerificaOprire', 'Set ol = Nothing', 'MailFacturaMin') if x not in c]
    k = sursa('Ep1.bas')
    rele += [x for x in ('"VPSX Oms-prod*"', '"OMS Print-to-File Result*"', '"ep1*.pdf"') if x not in k]
    f = _caz(corp('Flux.bas', 'ExecutaPas'), 'FACTURA_MAIL')
    rele += ['Flux: ' + x for x in ('Ep1.FacturaDinMail', 'DosarTichetRulare()') if x not in f]
    if 'NrProduseSpares' in f or not re.search(r'^ +AdaugaTabel caleFormular, dest, tmp, pas$', c, re.M):
        rele.append('Factura Spares trebuie sa includa tabelul indiferent de numarul produselor')
    if 'Sabloane.EsteFacturaSimpla()' not in c or 'PublicaFacturaSimpla dest, tmp, pas' not in c:
        rele.append('Factura Chargeable / JackR_EP1 (fara tabel) trebuie publicata prin PublicaFacturaSimpla')
    fs = corp('Sabloane.bas', 'EsteFacturaSimpla')
    if 'EsteChargeable()' not in fs or 'EsteJackR()' not in fs:
        rele.append('Sabloane.EsteFacturaSimpla trebuie sa cuprinda Chargeable si JackR_EP1 (v3.73)')
    if 'EsteFacturaSimpla() And Not Sabloane.EsteIntercompany()' not in c or 'mCale' not in f:
        rele.append('Factura intercompany trebuie sa foloseasca formularul facturii curente pentru anexa')
    a = corp('Ep1.bas', 'AdaugaTabel')
    if not (0 <= a.find('If Sabloane.EsteIntercompany() Then') < a.find('Binder.CapturaIntercompanyInPdf caleFormular')
            < a.find('Binder.TabelInPdf caleFormular') < a.find('Binder.RuleazaPython("uneste ')):
        rele.append('AdaugaTabel trebuie sa exporte captura sau tabelul inainte de unire')
    ic = corp('Sabloane.bas', 'CompleteazaIntercompany')
    if 'Binder.ZonaCapturiiIntercompany(ws,' not in ic or 'lipseste captura tabelului' not in ic:
        rele.append('Intercompany: captura tabelului trebuie verificata odata cu formularul')
    return not rele, rele


def binder_final_g6():
    """BINDER_FINAL: Spares scrie in G6 (rosu), Chargeable in F6 (negru), pagina inlocuita de Python, <nr>_<tichet>.pdf."""
    c = corp('Ep1.bas', 'BinderFinal')
    rele = [x for x in ('CELULA_NUMAR', 'vbRed', 'CELULA_NUMAR_CHARGEABLE', 'vbBlack', 'Sabloane.EsteChargeable()',
                        '"final ', 'Ep1Logica.NumeBinderFinal', 'Binder.FormularInPdf') if x not in c]
    if 'Private Const CELULA_NUMAR As String = "G6"' not in sursa('Ep1.bas'):
        rele.append('CELULA_NUMAR <> G6')
    if 'Private Const CELULA_NUMAR_CHARGEABLE As String = "F6"' not in sursa('Ep1.bas'):
        rele.append('CELULA_NUMAR_CHARGEABLE <> F6')
    if not _caz(corp('Flux.bas', 'ExecutaPas'), 'BINDER_FINAL'):
        rele.append('Flux nu trateaza BINDER_FINAL')
    return not rele, rele


def inchidere_ataseaza_si_copiaza():
    """La tichetele EP1 (Spares / Chargeable): PDF-urile se ataseaza inainte de inchidere, dosarul se copiaza pe share dupa."""
    c = corp('Flux.bas', 'InchideTichetul')
    i_at, i_in, i_sh = c.find('Ep1.AtaseazaPdfuri'), c.find('Tichete.InchideTichet'), c.find('Ep1.CopiazaPeShare')
    rele = []
    if not (0 <= i_at < i_in < i_sh):
        rele.append('ordinea AtaseazaPdfuri (%d) < InchideTichet (%d) < CopiazaPeShare (%d)' % (i_at, i_in, i_sh))
    if 'RedenumesteDupaFactura' in sursa('Flux.bas') or 'RedenumesteDupaFactura' in sursa('Binder.bas'):
        rele.append('redenumirea din v3.47 inca exista')
    sh = corp('Ep1.bas', 'CopiazaPeShare')
    rele += ['CopiazaPeShare: ' + x for x in ('DosarShareTichet()', 'Ep1Logica.SubdosarShare(Date)', 'CopyFolder', 'Jurnal.Scrie')
             if x not in sh]
    radacina = corp('Ep1.bas', 'DosarShareTichet')
    if ('If Sabloane.EsteIntercompany() Then share = Ep1Logica.DosarShareIntercompany(share)' not in radacina
            or '"DosarShare3rdPartyHCGB"' not in radacina or '"DosarShareSpares"' not in radacina
            or 'DosarShareTichet()' not in corp('Ep1.bas', 'VerificaMediu')):
        rele.append('Verificarea si copierea folosesc aceeasi destinatie, cu folderul 30 doar la Intercompany')
    return not rele, rele


def tichete_ep1():
    """Tichete: atasare (base64 din fisier), Awaiting Info, credit note dupa Service offering; credit note EP1 oprit inainte de SAP."""
    rele = []
    for proc, frag in (('AtaseazaFisier', ('BrowserLogica.ScriptAtaseazaFisier', 'Base64Fisier(')),
                       ('Base64Fisier', ('bin.base64', 'ADODB.Stream')),
                       ('AwaitingInfo', ('BrowserLogica.ScriptAwaitingInfo',)),
                       ('EsteCreditNote', ('BrowserLogica.ScriptCampuriTichet', '"credit"'))):
        c = corp('Tichete.bas', proc)
        rele += ['%s: %s' % (proc, x) for x in frag if x not in c] if c else ['lipseste Tichete.' + proc]
    f = corp('Flux.bas', 'FormularDescarcat')
    rele += ['FormularDescarcat: ' + x for x in ('Tichete.EsteCreditNote', '"EP1"') if x not in f]
    return not rele, rele


def config_si_meniu_ep1():
    """Config DosarShare3rdPartyHCGB (gol) si MailFacturaMin (10); meniul Panoului alege dosarul de pe share."""
    st = sursa('Setari.bas')
    rele = [x for x in ('"DosarShare3rdPartyHCGB", ""', '"MailFacturaMin", "10"') if x not in st]
    if 'Dosar share 3rdPartyHCGB...|Ep1.AlegeDosarShare' not in corp('Interfata.bas', 'MeniuUnelte'):
        rele.append('meniul fara Dosar share 3rdPartyHCGB...')
    if not corp('Ep1.bas', 'AlegeDosarShare'):
        rele.append('lipseste Ep1.AlegeDosarShare')
    return not rele, rele


def fara_cai_de_retea_in_proiect():
    """Nicio cale de retea (\\\\server.domeniu\\...) in sursele livrate, pasi, sabloane sau ghid: share-ul sta doar in Config."""
    radacina = os.path.dirname(AICI)
    fisiere = [os.path.join(VBA, f) for f in os.listdir(VBA) if f.endswith(('.bas', '.cls'))]
    for d in ('pasi_livrate', 'sabloane_livrate'):
        fisiere += [os.path.join(AICI, d, f) for f in os.listdir(os.path.join(AICI, d))]
    fisiere += [os.path.join(radacina, 'livrabile', 'GHID.md'), os.path.join(radacina, 'CLAUDE.md'),
                os.path.join(AICI, 'README.md'), os.path.join(AICI, 'EditorPasi.tmpl')]
    rele = []
    for f in fisiere:
        if os.path.exists(f) and re.search(r'\\\\[A-Za-z0-9-]+\.[A-Za-z0-9-]+\.[A-Za-z]', open(f, encoding='latin-1').read()):
            rele.append(os.path.relpath(f, radacina))
    return not rele, rele



def _ascunderi(text, module):
    """(procedura, nume) pentru variabilele / parametrii cu numele unui modul folositi ca Modul.X in aceeasi procedura
    (in VBA variabila ascunde modulul: Binder.FaDosar devine eroare de compilare)."""
    rele = []
    for m in re.finditer(r'^(?:Public |Private )?(?:Sub|Function) (\w+)\((.*?)\).*?^End (?:Sub|Function)', text, re.M | re.S | re.I):
        corpul = m.group(0)
        decl = m.group(2) + '\n' + '\n'.join(re.findall(r'^\s*(?:Dim|Static)\s+(.*)$', corpul, re.M))
        for nume in re.findall(r'(?:^|,|\n)\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)(?:\(\))?\s+As\b', decl):
            if nume.lower() in module and re.search(r'\b%s\.\w' % re.escape(nume), corpul, re.I):
                rele.append('%s: %s' % (m.group(1), nume))
    return rele


def nume_locale_nu_ascund_module():
    """Nicio variabila locala / parametru cu numele unui modul folosit ca Modul.X in aceeasi procedura."""
    module = {f.rsplit('.', 1)[0].lower() for f in os.listdir(VBA) if f.endswith(('.bas', '.cls'))}
    proba = 'Public Sub P()\n    Dim binder As String\n    Binder.FaDosar binder\nEnd Sub\n'
    if not _ascunderi(proba, {'binder'}):
        return False, 'regula nu prinde exemplul (Dim binder + Binder.FaDosar)'
    rele = []
    for f in sorted(os.listdir(VBA)):
        if f.endswith(('.bas', '.cls')):
            rele += ['%s %s' % (f, x) for x in _ascunderi(sursa(f), module)]
    return not rele, rele



# ---- review v3.48 ----
def cod_tva_intrebat_o_data():
    """A4/A0 nu se pierde intre verificare si rulare (mCodTva golit inainte de VerificaFormular); la Continua se cauta
    {COD_TVA} doar de la pasul de reluare; InputBox-ul vine in fata (in Tichete Edge e deasupra)."""
    rf = corp('Flux.bas', 'RuleazaFlux')
    i_res, i_ver = rf.find('mCodTva = ""'), rf.find('VerificaFormular(v, sarite')
    rele = [] if 0 <= i_res < i_ver else ['mCodTva golit dupa VerificaFormular (%d, %d)' % (i_res, i_ver)]
    if rf.count('mCodTva = ""') != 1:
        rele.append('mCodTva golit de %d ori in RuleazaFlux' % rf.count('mCodTva = ""'))
    vf = corp('Flux.bas', 'VerificaFormular')
    i_ct = vf.find('"{COD_TVA}"')
    if i_ct < 0 or 'mDeLa' not in vf[max(0, i_ct - 250):i_ct]:
        rele.append('VerificaFormular: {COD_TVA} cautat de la pasul de reluare (mDeLa)')
    ct = corp('Flux.bas', 'CodTvaRulare')
    if not (0 <= ct.find('AduExcelInFata') < ct.find('InputBox')):
        rele.append('CodTvaRulare: AduExcelInFata inainte de InputBox')
    return not rele, rele


def formularul_deschis_ca_si_copie():
    """Binder-ul final si tabelul lucreaza pe o copie a formularului (al tau, deschis in Excel, nu se atinge si nu se inchide)."""
    rele = []
    for proc in ('FormularInPdf', 'TabelInPdf'):
        c = corp('Binder.bas', proc)
        if 'DeschideCitire(caleFormular)' in c or 'CopieDeLucru(caleFormular)' not in c:
            rele.append(proc + ': deschide CopieDeLucru(caleFormular)')
        if not re.search(r'(?s)Curata:.*StergeFisier copie.*Esec:.*Resume Curata', c):
            rele.append(proc + ': copia stearsa si la eroare')
    cl = corp('Binder.bas', 'CopieDeLucru')
    rele += ['CopieDeLucru: ' + x for x in ('CopyFile', 'Environ$("TEMP")') if x not in cl]
    return not rele, rele


def factura_mail_erori_corecte():
    """FACTURA_MAIL: Stop ramane Stop, eroarea reala nu e ascunsa de curatenie, timeout-ul nu propune Invata diferenta,
    mailurile OMS filtrate dupa subiect (o reluare tarzie gaseste mailul si cu Inbox plin)."""
    c = corp('Ep1.bas', 'FacturaDinMail')
    rele = []
    if 'Kill ' in c:
        rele.append('Kill in curatenie (ridica File not found)')
    if 'Resume Curata' not in c or 'ERR_OPRIRE' not in c:
        rele.append('Resume la curatenie + ERR_OPRIRE ridicat neschimbat')
    if re.search(r'Err\.Raise ERR_TIMEOUT', c):
        rele.append('timeout ca ERR_TIMEOUT (Flux propune Invata diferenta)')
    if 'Restrict(' not in c or 'urn:schemas:httpmail:subject' not in c:
        rele.append('Inbox fara filtru dupa subiect')
    return not rele, rele


def credit_limit_asteapta_sap():
    """CREDIT_LIMIT judeca dupa ce SAP s-a linistit (SAP lent nu e luat drept credit limit)."""
    c = corp('Ep1.bas', 'CreditLimit')
    rele = [x for x in ('SapNavigare.AsteaptaSchimbare',) if x not in c]
    # v4.00: nu mai sunt 5 s fixe; se iese mai devreme doar cand in fata e alt ecran SAP, neschimbat 0,5 s
    if 'AsteaptaSecunde ASTEAPTA_CREDIT_SEC' in c or 'AsteaptaRaspunsCredit(titlu, clase)' not in c:
        rele.append('CreditLimit: asteptarea de dupa ENTER nu e AsteaptaRaspunsCredit')
    if c.index('AsteaptaRaspunsCredit(') > c.index('SapNavigare.AsteaptaSchimbare'):
        rele.append('CreditLimit: AsteaptaRaspunsCredit dupa verificare')
    a = corp('Ep1.bas', 'AsteaptaRaspunsCredit')
    if not ('Do While Cronometru() - t0 < ASTEAPTA_CREDIT_SEC' in a and 'Potriveste(t, titlu, False)' in a
            and 'CREDIT_ECRAN_NOU_MS' in a and 'Potriveste(ClasaFereastra(h), clase, True)' in a):
        rele.append('AsteaptaRaspunsCredit: lipseste limita, titlul pasului, clasa SAP sau ecranul nou stabil')
    return not rele, rele


def atasari_fara_dubluri():
    """La reluare, un PDF deja atasat la tichet nu se mai ataseaza o data."""
    c = corp('Ep1.bas', 'AtaseazaPdfuri')
    rele = []
    verifica = corp('Tichete.bas', 'AtasamentIdentic')
    for text in ('ScriptListaAtasamente(Tabel(), sysId, nume)', 'ScriptDescarcaAtasament', 'vbBinaryCompare', 'Err.Raise'):
        if text not in verifica:
            rele.append('Verificare continut lipsa: ' + text)
    if not (0 <= c.find('If Not fso.FileExists') < c.find('Tichete.AtasamentIdentic') < c.find('Tichete.AtaseazaFisier')):
        rele.append('Cele doua PDF-uri trebuie verificate inainte de incarcare')
    mail = corp('Ep1.bas', 'FacturaDinMail')
    tabel = corp('Ep1.bas', 'AdaugaTabel')
    if 'CopyFile' in mail or 'On Error GoTo Esec' in tabel or 'tmp & "\\factura.pdf' not in tabel:
        rele.append('Factura trebuie publicata numai dupa unirea cu tabelul')
    return not rele, rele


def dosar_tichet_dupa_factura():
    """Dupa Post, lipsa dosarului (binder oprit / esuat) nu opreste rularea: dosarul se face; fara Binder1.pdf, binder-ul
    final se sare cu rand in Log."""
    ex = corp('Flux.bas', 'ExecutaPas')
    rele = []
    for a in ('FACTURA_MAIL', 'BINDER_FINAL'):
        if 'DosarTichetRulare()' not in _caz(ex, a):
            rele.append(a + ': DosarTichetRulare()')
    d = corp('Flux.bas', 'DosarTichetRulare')
    if 'Binder.FaDosar' not in d or 'Binder.DosarTichet(' not in d:
        rele.append('DosarTichetRulare: DosarTichet sau FaDosar')
    bf = corp('Ep1.bas', 'BinderFinal')
    if 'lipseste Binder1.pdf in " & dosar' in bf and 'Err.Raise' in bf.split('lipseste Binder1.pdf')[0].splitlines()[-1]:
        rele.append('BinderFinal: Binder1.pdf lipsa ridica eroare')
    if 'BINDER: lipseste Binder1.pdf' not in bf:
        rele.append('BinderFinal: Binder1.pdf lipsa -> rand BINDER in Log')
    return not rele, rele



def spares_tabel_lung():
    """Un formular Spares cu tabelul lung (subsolul pe la randul 350) se recunoaste: la recunoastere se citesc destule randuri."""
    m = re.search(r'Private Const MAX_RANDURI As Long = (\d+)', sursa('Sabloane.bas'))
    ok = bool(m) and int(m.group(1)) >= 1000
    return ok, 'MAX_RANDURI = %s (trebuie >= 1000)' % (m.group(1) if m else '?')



def spares_subsol_pe_langa():
    """Formularul Spares cu PO / General Text scrise pe langa campuri: robotul le ia de acolo (cu rand in Log), PO-ul fara
    prefixul "PO"; celulele invatate ale campurilor se golesc inainte de cautare (un PO completat nu devine General Text)."""
    c = corp('Sabloane.bas', 'CompleteazaSubsolSpares')
    rele = ['CompleteazaSubsolSpares: ' + x for x in ('Ep1Logica.CautaSubsol(', 'Ep1Logica.FaraPrefixPo(', '= Empty',
                                                      'Jurnal.Scrie', '"Purchase Order Number"', '"General Text"',
                                                      '"Contact Name at Company"') if x not in c]
    r = corp('Sabloane.bas', 'CautaSablon')
    if not (0 <= r.find('CitesteCampuri ws') < r.find('CompleteazaSubsolSpares ws')):
        rele.append('CautaSablon: CompleteazaSubsolSpares dupa CitesteCampuri')
    return not rele, rele



def share_negales_in_log():
    """Fara Dosar share 3rdPartyHCGB ales, Log-ul spune ca dosarul nu s-a copiat (nu se sare in tacere)."""
    c = corp('Ep1.bas', 'CopiazaPeShare')
    i_gol = c.find('If Len(share) = 0')
    i_log = c.find('BINDER: Dosar share 3rdPartyHCGB')
    ok = i_gol >= 0 and i_log > i_gol and 'Jurnal.Scrie' in c[i_gol:i_log]
    return ok, 'CopiazaPeShare: rand in Log cand DosarShare3rdPartyHCGB e gol'


def chargeable_ep1_legat():
    """v3.57: Chargeable pe EP1 - binder + PrintArea A1:J, text 3 randuri, PO extras sau cerut prin InputBox,
    redenumirea DosarSpares/DosarShareSpares migrata la Importa."""
    rele = []
    if 'EsteSablonEp1' not in corp('Flux.bas', 'EsteSparesEp1'):
        rele.append('Flux.EsteSparesEp1 nu foloseste Binder.EsteSablonEp1')
    vf = corp('Flux.bas', 'VerificaFormular')
    cp = corp('Flux.bas', 'CerePoChargeable')
    if 'Sabloane.EsteFacturaSimpla()' not in vf or 'CerePoChargeable' not in vf or 'VerificaJackR' not in vf:
        rele.append('VerificaFormular nu cere PO lipsa pentru Chargeable / JackR_EP1 sau nu verifica JackR_EP1 (v3.73)')
    if not (0 <= cp.find('AduExcelInFata') < cp.find('InputBox')) or 'SeteazaPoChargeable' not in cp:
        rele.append('CerePoChargeable: AduExcelInFata inainte de InputBox + SeteazaPoChargeable')
    ts = corp('Sabloane.bas', 'TextSparesFormular')
    if 'EsteChargeable()' not in ts or 'Ep1Logica.TextChargeable(' not in ts:
        rele.append('TextSparesFormular nu trateaza Chargeable')
    pf = corp('Binder.bas', 'PregatesteFoile')
    if 'PrintArea = "A1:J"' not in pf or 'EsteFormularChargeable' not in pf:
        rele.append('Binder.PregatesteFoile fara PrintArea A1:J pentru Chargeable')
    imp = sursa('Importa.bas')
    if 'DosarSpares=Dosar3rdPartyHCGB' not in imp or 'DosarShareSpares=DosarShare3rdPartyHCGB' not in imp:
        rele.append('Importa nu migreaza DosarSpares / DosarShareSpares')
    t = _caz(corp('Flux.bas', 'ExecutaPas'), 'TASTE')
    if 'Rezolva(' not in t or 'Tastatura.ApasaTaste text, h' not in t:
        rele.append('Flux Case TASTE nu rezolva {F:...} (Amount in LC: GBP=TAB / EUR=TAB*2)')
    return not rele, rele


def lista_tichete_clipboard_si_vbalint():
    """CereTichetAles foloseste metodele reale din Clipboard (Citeste / Pune) cu protectie la clipboard ocupat,
    iar vbalint.py prinde apelurile la membri inexistenti sau privati din alte module."""
    import shutil, subprocess, tempfile
    rele = []
    ca = corp('Interfata.bas', 'CereTichetAles')
    lc = corp('Interfata.bas', 'ListaTicheteDinClipboard')
    if 'ListaTicheteDinClipboard()' not in ca:
        rele.append('CereTichetAles nu cheama ListaTicheteDinClipboard()')
    for x in ('On Error Resume Next', 'Clipboard.Citeste()', 'Clipboard.Pune '):
        if x not in lc:
            rele.append('ListaTicheteDinClipboard fara ' + x)
    if 'CitesteText' in sursa('Interfata.bas') or 'PuneText' in sursa('Interfata.bas'):
        rele.append('Interfata contine inca CitesteText / PuneText')
    tmp = tempfile.mkdtemp(prefix='test_vbalint_')
    try:
        open(os.path.join(tmp, 'M1.bas'), 'w', encoding='utf-8').write(
            'Attribute VB_Name = "M1"\nOption Explicit\nPublic Function Ok() As String\nEnd Function\nPrivate Sub Ascuns()\nEnd Sub\n')
        open(os.path.join(tmp, 'M2.bas'), 'w', encoding='utf-8').write(
            'Attribute VB_Name = "M2"\nOption Explicit\nPublic Sub P()\n    Dim s As String\n    s = M1.Inexistent()\n    M1.Ascuns\nEnd Sub\n')
        r = subprocess.run([sys.executable, os.path.join(AICI, 'vbalint.py'), tmp], capture_output=True, text=True)
        out = r.stdout + r.stderr
        if r.returncode == 0 or 'M1.Inexistent' not in out or 'M1.Ascuns' not in out:
            rele.append('vbalint nu prinde M1.Inexistent / M1.Ascuns: ' + out.strip()[:200])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return not rele, rele


def opreste_fara_ascundere_stare_si_vbalint():
    """OpresteRobot nu declara variabila locala `stare` care ar ascunde Sub Stare (eroare de compilare Excel in v3.60),
    iar vbalint.py prinde variabilele locale care ascund proceduri din acelasi modul apelate ca Sub sau cu ()."""
    import shutil, subprocess, tempfile
    rele = []
    op = corp('Interfata.bas', 'OpresteRobot')
    if re.search(r'^\s*Dim\s+stare\b', op, re.M | re.I):
        rele.append('Interfata.OpresteRobot declara Dim stare care ascunde Sub Stare')
    if 'Stare "Oprire ceruta' not in op:
        rele.append('Interfata.OpresteRobot nu apeleaza Stare')
    tmp = tempfile.mkdtemp(prefix='test_vbalint_shadow_')
    try:
        open(os.path.join(tmp, 'M1.bas'), 'w', encoding='utf-8').write(
            'Attribute VB_Name = "M1"\nOption Explicit\n'
            'Public Sub Stare(ByVal s As String)\nEnd Sub\n'
            'Private Function Calculeaza(ByVal x As Long) As Long\nEnd Function\n'
            'Public Sub P()\n    Dim stare As String\n    Dim calculeaza As Long\n'
            '    Stare "stop"\n    calculeaza = Calculeaza(1)\nEnd Sub\n')
        r = subprocess.run([sys.executable, os.path.join(AICI, 'vbalint.py'), tmp], capture_output=True, text=True)
        out = r.stdout + r.stderr
        if r.returncode == 0 or 'ascunde procedura Stare' not in out or 'ascunde procedura Calculeaza' not in out:
            rele.append('vbalint nu prinde ascunderea procedurilor locale: ' + out.strip()[:220])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return not rele, rele


def jackr_ep1_legat():
    """v3.73: JackR_EP1 (VO Invoice Request Form) pe EP1 - binder / atasare / share, verificarea inainte de binder si
    de SAP (Credit, moneda, Net + VAT = Gross), doar foaia completata in PDF, numarul in C3, checklist cu prefix;
    PT fara cost center -> tichetul sarit inainte de SAP."""
    rele = []
    if 'SABLON_JACKR' not in corp('Binder.bas', 'EsteSablonEp1'):
        rele.append('Binder.EsteSablonEp1 fara JackR_EP1')
    if 'Public Const SABLON_JACKR As String = "JackR_EP1"' not in sursa('Binder.bas'):
        rele.append('lipseste Binder.SABLON_JACKR = "JackR_EP1"')
    if 'CompleteazaJackR ws' not in corp('Sabloane.bas', 'CautaSablon'):
        rele.append('CautaSablon nu completeaza JackR_EP1')
    fd = corp('Flux.bas', 'FormularDescarcat')
    if not (0 <= fd.find('VerificaJackR') < fd.find('Binder.FaBinder')):
        rele.append('FormularDescarcat: VerificaJackR inainte de Binder.FaBinder')
    pf = corp('Binder.bas', 'PregatesteFoile')
    if 'AscundeFoiJackRGoale wb' not in pf or 'InStr(fisier, CHECKLIST) > 0' not in pf:
        rele.append('PregatesteFoile: foile JackR goale ascunse + checklist oriunde in nume')
    if 'Visible = XL_ASCUNSA' not in corp('Binder.bas', 'AscundeFoiJackRGoale'):
        rele.append('AscundeFoiJackRGoale nu ascunde foile goale')
    bf = corp('Ep1.bas', 'BinderFinal')
    if 'Sabloane.EsteJackR()' not in bf or 'CELULA_NUMAR_JACKR' not in bf:
        rele.append('BinderFinal fara JackR_EP1')
    if 'Private Const CELULA_NUMAR_JACKR As String = "C3"' not in sursa('Ep1.bas'):
        rele.append('CELULA_NUMAR_JACKR <> C3')
    if 'Ep1Logica.TextJackR(' not in corp('Sabloane.bas', 'TextSparesFormular'):
        rele.append('TextSparesFormular nu trateaza JackR_EP1')
    if 'Ep1Logica.TextPoF22(EsteJackR()' not in corp('Sabloane.bas', 'InlocuiesteUna'):
        rele.append('forma TEXT_PO_EP1 lipseste din InlocuiesteUna')
    vf = corp('Flux.bas', 'VerificaFormular')
    if 'Sabloane.LipsaCentruCostPt(' not in vf or 'ERR_CONFIG' not in vf:
        rele.append('VerificaFormular: PT fara cost center -> ERR_CONFIG')
    # v3.74: ZLA8 / SAN - tot Vertragsnummer in textul facturii; fara PO sau tichet CS -> oprire inainte de SAP
    if '|RAND_NOU_PO_PT}' not in vf or 'Sabloane.LipsaReferinteVanzarePt(' not in vf:
        rele.append('VerificaFormular: ZLA8 / SAN fara PO sau tichet CS in Vertragsnummer -> ERR_CONFIG')
    iu = corp('Sabloane.bas', 'InlocuiesteUna')
    if '"RAND_NOU_PO_PT"' not in iu or 'SablonLogica.TextVanzarePt(' not in iu:
        rele.append('forma RAND_NOU_PO_PT lipseste din InlocuiesteUna')
    if '"RAND_NOU_PO_PT"' not in corp('Sabloane.bas', 'ProblemaAlternativa'):
        rele.append('RAND_NOU_PO_PT nu e optionala in ProblemaAlternativa')
    pa = corp('Sabloane.bas', 'ProblemaAlternativa')
    if '"PO_VANZARE_PT"' not in pa or 'EsteVanzarePtCurenta()' not in pa or '"PO_VANZARE_PT"' not in iu:
        rele.append('PO_VANZARE_PT: doar la ZLA8 / SAN, in ProblemaAlternativa si InlocuiesteUna')
    return not rele, rele


def sentry_doar_citire():
    """SENTRY MODE (v3.80): doar citire. Modulul Sentry nu cheama nimic care scrie in ServiceNow, in SAP sau in Config,
    scripturile lui fac doar GET; ceasul (OnTime) sare cat ruleaza robotul si se anuleaza la inchiderea registrului;
    butonul din Panou, meniul Unelte, OPRESTE si build-ul il cunosc."""
    rele = []
    s = sursa('Sentry.bas')
    for interzis in ('InchideTichet', 'AtaseazaFisier', 'AwaitingInfo', 'ScriptActualizeaza', 'ScriptProposeSolution',
                     'ScriptAprobare', 'InitiazaAprobare', 'RuleazaFlux', 'RuleazaDeLaPas', 'Tastatura.', 'SendKeys',
                     'Rezultate.', 'ScriptDiagAprobarePagina(primul, True)'):
        if interzis in s:
            rele.append('Sentry.bas scrie sau apasa ceva: ' + interzis)
    # v3.81: in Config scrie doar comutatorul listelor
    if s.count('CfgSet') != s.count('Setari.CfgSet "SentryListeOprite"'):
        rele.append('Sentry.bas scrie in Config si altceva decat SentryListeOprite')
    for proc in ('ScriptTicheteSentry', 'ScriptDefinitieLista'):
        js = corp('BrowserLogica.bas', proc)
        if not js or re.search(r"method\s*:|PATCH|POST|PUT|DELETE", js):
            rele.append(proc + ' trebuie sa faca doar GET')
    tic = corp('Sentry.bas', 'Tic')
    if 'Flux.InRulare' not in tic or 'Programeaza SECUNDE_VERIFICARE' not in tic or 'On Error GoTo Eroare' not in tic:
        rele.append('Sentry.Tic: sare cat ruleaza robotul, se reprogrameaza, nu lasa erori necontrolate')
    if 'Sentry.OpresteLaInchidere' not in corp('ThisWorkbook.cls', 'Workbook_BeforeClose'):
        rele.append('la inchiderea registrului Sentry nu se opreste (OnTime ar redeschide fisierul)')
    if 'Application.OnTime mUrmatoarea, "\'" & ThisWorkbook.Name & "\'!" & MACRO_TIC, , False' not in s:
        rele.append('Sentry: programarea OnTime nu se anuleaza')
    if '"Sentry.Meniu"' not in corp('Pupitru.bas', 'Macro'):
        rele.append('butonul pp_sentry fara Sentry.Meniu (v3.81)')
    mn = corp('Sentry.bas', 'Meniu')
    if '|Sentry.Comuta"' not in mn or '"|Sentry.ComutaLista"' not in mn or '|Sentry.Diagnostic"' not in mn:
        rele.append('meniul SENTRY: porneste / opreste, listele si Diagnostic')
    if 'If Not activa And Not citesc Then' not in corp('Sentry.bas', 'CitesteListele') or \
            'If UBound(p) > 4 And activa Then' not in corp('Sentry.bas', 'CitesteListele'):
        rele.append('CitesteListele: o lista oprita nu da tichete')
    meniu = corp('Interfata.bas', 'MeniuUnelte')
    if '|Sentry.Comuta"' not in meniu or '|Sentry.Diagnostic"' not in meniu:
        rele.append('meniul Unelte fara SENTRY MODE / Diagnostic Sentry')
    if 'Sentry.Opreste' not in corp('Interfata.bas', 'OpresteRobot'):
        rele.append('OPRESTE nu opreste Sentry')
    for b in ('build_all.sh', 'build_fara_licenta.sh'):
        if ',Pupitru,Sentry,' not in open(os.path.join(AICI, b), encoding='utf-8').read():
            rele.append(b + ' fara modulul Sentry')
    if '"SentryListe"' not in sursa('Setari.bas'):
        rele.append('Config fara SentryListe')
    return not rele, rele


def sentry_procesare_sigura():
    """SENTRY MODE (v3.81) proceseaza doar in Real si doar dupa toate verificarile, in ordine: Test = doar citire, o oprire
    neterminata, ecranul blocat, inactivitatea, anuntul cu timp, apoi tichetul se noteaza (o incercare), Assign to me doar
    la tichetele nealocate (niciodata la ale altora) si abia apoi robotul. Fluxul in modul Sentry nu deschide ferestrele de
    raport si nu intreaba la starea tichetului; Assign to me recitesc tichetul inainte de buton."""
    rele = []
    inc = corp('Sentry.bas', 'IncearcaUnTichet')
    ordine = ['Setari.CfgBoolOptional("DryRun", True)', 'Interfata.OprireNeterminata()', 'EcranBlocat()', 'SecundeInactiv()',
              'Tichete.IntrebareCuTimp(', 'BrowserLogica.AdaugaSaritSentry(', 'If BrowserLogica.CategorieCereAssign(cat) Then',
              'Tichete.AssignToMe(', 'Interfata.PornesteDinSentry(']
    # v4.04: fiecare cautat dupa cel de dinainte (AdaugaSaritSentry apare si mai sus, la tichetele cu problema la pregatire)
    poz, de_la = [], 0
    for x in ordine:
        k = inc.find(x, de_la)
        poz.append(k)
        if k >= 0:
            de_la = k + 1
    if -1 in poz or poz != sorted(poz):
        rele.append('IncearcaUnTichet: verificarile nu sunt toate si in ordine: ' + str(list(zip(ordine, poz))))
    if inc.count('Tichete.AssignToMe(') != 1:
        rele.append('Assign to me trebuie sa apara o singura data, sub CategorieCereAssign')
    cere = corp('BrowserLogica.bas', 'CategorieCereAssign')
    if 'SENTRY_NEALOCAT' not in cere or 'SENTRY_ALTUL' in cere or 'SENTRY_DE_PROCESAT' in cere:
        rele.append('CategorieCereAssign: doar tichetele nealocate')
    s = sursa('Sentry.bas')
    if 'MAX_PROBLEME_LA_RAND As Long = 3' not in s or 'Pauza "rularea s-a oprit' not in s:
        rele.append('Sentry: pauza dupa 3 probleme la rand si dupa o oprire')
    flux = corp('Flux.bas', 'RuleazaFlux')
    if 'Or mSentry)' not in flux:
        rele.append('Flux: rularea din Sentry trebuie sa fie lista (problemele se sar)')
    i, j = flux.find('If mSentry Then'), flux.find('AfiseazaRaportLista totalLista')
    if i < 0 or j < 0 or i > j or 'If mSentry Then mRezultatSentry = "OPRIT: "' not in flux:
        rele.append('Flux: in Sentry raportul merge in Log (fara fereastra), iar oprirea da OPRIT')
    conf = corp('Flux.bas', 'ConfirmaStareTichet')
    if conf.find('If mSentry Then') < 0 or conf.find('If mSentry Then') > conf.find('Tichete.IntrebareCuTimp('):
        rele.append('Flux.ConfirmaStareTichet: in Sentry fara intrebare (New doar dupa Assign to me)')
    asg = corp('Tichete.bas', 'AssignToMe')
    a, b = asg.find('If Len(CStr(f(3))) > 0 Then'), asg.find('BrowserLogica.ScriptAssignToMe(')
    if a < 0 or b < 0 or a > b or 'ArataTichet sysId' not in asg:
        rele.append('Tichete.AssignToMe: recitesc tichetul (al altcuiva = nu-l ating) inainte de buton')
    return not rele, rele


def taburi_vechi_inchise():
    """v3.82: inainte de fiecare tichet (Tichete.ArataTichet) se inchid taburile vechi din Workspace (Config
    TichetInchideTaburi), iar o problema nu opreste deschiderea tichetului; scriptul apasa doar Close Tab si Cancel."""
    rele = []
    arata = corp('Tichete.bas', 'ArataTichet')
    if arata.find('InchideTaburiVechi') < 0 or arata.find('InchideTaburiVechi') > arata.find('Browser.Deschide'):
        rele.append('ArataTichet: taburile vechi se inchid inainte de deschiderea tichetului')
    it = corp('Tichete.bas', 'InchideTaburiVechi')
    if 'Setari.CfgBoolOptional("TichetInchideTaburi", True)' not in it or 'On Error Resume Next' not in it or 'Err.Raise' in it:
        rele.append('InchideTaburiVechi: cu Config, fara sa opreasca tichetul la o problema')
    js = corp('BrowserLogica.bas', 'ScriptInchideTaburi')
    if 'Discard' in js or 'fetch(' in js or "buton(d,'Cancel')" not in js or '/^Close Tab (.+)$/' not in js:
        rele.append('ScriptInchideTaburi: doar Close Tab si Cancel, fara Discard si fara cereri')
    if '"TichetInchideTaburi"' not in sursa('Setari.bas'):
        rele.append('Config fara TichetInchideTaburi')
    return not rele, rele


def diagnostic_aprobare_doar_citire():
    """Diagnosticul de aprobare (meniul unelte): doar citire. Scripturile nu scriu in ServiceNow (doar GET),
    fereastra Initiate Approval se deschide doar la cerere si se inchide cu Cancel / Close, niciodata cu
    Request Approval; raportul merge in Log si intr-un .txt in Downloads."""
    rele = []
    if '"Diagnostic aprobare|Tichete.DiagnosticAprobare"' not in corp('Interfata.bas', 'MeniuUnelte'):
        rele.append('meniul unelte fara Diagnostic aprobare')
    d = corp('Tichete.bas', 'DiagnosticAprobare')
    for bucata in ('BrowserLogica.ScriptDiagAprobareDate(', 'BrowserLogica.ScriptDiagAprobarePagina(cerut, fereastra)',
                   'SysIdDupaNumar(', 'Capturi.ScrieText', 'Jurnal.Scrie', 'If Flux.InRulare Then', 'vbDefaultButton2'):
        if bucata not in d:
            rele.append('DiagnosticAprobare fara ' + bucata)
    for interzis in ('InchideTichet', 'AtaseazaFisier', 'AwaitingInfo', 'ScriptProposeSolution', 'Rezultate.'):
        if interzis in d:
            rele.append('DiagnosticAprobare scrie ceva: ' + interzis)
    date = corp('BrowserLogica.bas', 'ScriptDiagAprobareDate')
    if not date or re.search(r"method\s*:|PATCH|POST|PUT|DELETE", date):
        rele.append('ScriptDiagAprobareDate trebuie sa faca doar GET')
    pagina = corp('BrowserLogica.bas', 'ScriptDiagAprobarePagina')
    if "!/request approval/i.test(txt(c))" not in pagina or "buton(d,'Cancel')" not in pagina:
        rele.append('ScriptDiagAprobarePagina: inchide doar cu Cancel / Close, niciodata Request Approval')
    if "buton(document,'Initiate Approval')" not in pagina or "if(!O)" not in pagina:
        rele.append('ScriptDiagAprobarePagina: Initiate Approval doar la cerere')
    return not rele, rele


def driver_ascuns():
    """v3.84: msedgedriver porneste ascuns (CreateProcess cu CREATE_NO_WINDOW, rezerva Shell cu vbHide): fara consola si
    fara buton in bara de jos. Robotul il gaseste tot prin /status si il opreste prin /shutdown: la versiuni diferite
    (inainte de mesaj; acelasi fisier gresit nu se mai porneste pana nu e inlocuit) si din meniul unelte."""
    rele = []
    text = sursa('Browser.bas')
    pd = corp('Browser.bas', 'PornesteDriver')
    for bucata in ('CreateProcessW(0, StrPtr(cmd), 0, 0, 0, CREATE_NO_WINDOW, 0, 0, pornire, proces)',
                   'pornire.cb = LenB(pornire)', 'pornire.wShowWindow = SW_HIDE', 'Shell cmd, vbHide',
                   'CloseHandle proces.hThread', 'CloseHandle proces.hProcess', 'BrowserLogica.ComandaDriver('):
        if bucata not in pd:
            rele.append('PornesteDriver fara ' + bucata)
    if re.search(r'vbMinimizedNoFocus|vbNormalFocus|vbMinimizedFocus|vbMaximizedFocus|vbNormalNoFocus', pd):
        rele.append('PornesteDriver nu arata fereastra driverului')
    for const in ('Private Const CREATE_NO_WINDOW As Long = &H8000000', 'Private Const STARTF_USESHOWWINDOW As Long = &H1',
                  'Private Const SW_HIDE As Long = 0'):
        if const not in text:
            rele.append('lipseste ' + const)
    m = re.search(r'Private Type PornireProces(.*?)End Type', text, re.S)
    campuri = re.findall(r'^\s*(\w+) As (\w+)', m.group(1), re.M) if m else []
    if [t for _, t in campuri] != ['Long'] + ['LongPtr'] * 3 + ['Long'] * 8 + ['Integer'] * 2 + ['LongPtr'] * 4:
        rele.append('PornireProces nu are forma lui STARTUPINFOW: %r' % campuri)
    m = re.search(r'Private Type ProcesPornit(.*?)End Type', text, re.S)
    if not m or [t for _, t in re.findall(r'^\s*(\w+) As (\w+)', m.group(1), re.M)] != ['LongPtr', 'LongPtr', 'Long', 'Long']:
        rele.append('ProcesPornit nu are forma lui PROCESS_INFORMATION')
    po = corp('Browser.bas', 'Porneste')
    i_opreste, i_raise = po.find('oprit = OpresteDriver()'), po.find('Err.Raise ERR_CONFIG, "Browser", mMesajRefuz\n    End If')
    if i_opreste < 0 or i_raise < 0 or i_opreste > i_raise or 'BrowserLogica.MesajVersiuniDiferite(' not in po:
        rele.append('Porneste: la versiuni diferite opreste driverul inainte de mesaj')
    if 'If Len(mDriverRefuzat) > 0 And mDriverRefuzat = refuz Then Err.Raise' not in po or \
            po.find('mDriverRefuzat = refuz Then Err.Raise') > po.find('PornesteDriver'):
        rele.append('Porneste: acelasi fisier gresit nu se mai porneste pana nu e inlocuit')
    if 'fereastra neagra' in text:
        rele.append('Browser.bas mai pomeneste fereastra neagra a driverului')
    od = corp('Browser.bas', 'OpresteDriver')
    if '"/shutdown"' not in od or '"/status"' not in od or 'mSesiune = ""' not in od or 'Shell' in od:
        rele.append('OpresteDriver: /shutdown, verificare pe /status, fara alte procese')
    meniu = corp('Browser.bas', 'OpresteDriverDinMeniu')
    if 'If Flux.InRulare Then' not in meniu or 'On Error GoTo' not in meniu:
        rele.append('OpresteDriverDinMeniu: nu in rulare, cu tratare de erori')
    if '"Opreste msedgedriver|Browser.OpresteDriverDinMeniu"' not in corp('Interfata.bas', 'MeniuUnelte'):
        rele.append('meniul unelte fara Opreste msedgedriver')
    return not rele, rele


def instalare_automata_la_porneste():
    """v3.92: la prima pornire din sesiune (PORNESTE, nu Continua de la pasul) robotul verifica si instaleaza pypdf,
    Pillow, extract-msg si Tesseract: fara ferestre, fara MsgBox, o problema doar in Log; instalatorul Tesseract e
    verificat cu SHA-256 inainte de pornire si ruleaza fara administrator. v3.93: in fundal (PORNESTE nu asteapta),
    doar pasii cu Python asteapta sfarsitul, cu OPRESTE activ; dependinte.ok = la deschiderile urmatoare nu se verifica."""
    rele = []
    flux = corp('Flux.bas', 'RuleazaFlux')
    i = flux.find('Binder.InstaleazaDependinte')
    if i < 0 or flux.rfind('If idxLista = 0 And mDeLa = 0 Then', 0, i) < 0:
        rele.append('RuleazaFlux: instalarea doar la o pornire noua (idxLista = 0, mDeLa = 0)')
    elif not (flux.find('Licenta.EsteBlocat()') < i < flux.find('Tichete.ListaTicheteOpen()')):
        rele.append('RuleazaFlux: instalarea dupa licenta si inainte de tichete')
    inst = corp('Binder.bas', 'InstaleazaDependinte')
    for bucata in ('If mDepGata Or mDepIncercat Then Exit Sub', 'Setari.CfgBoolOptional("InstalareAutomata", True)',
                   ', 0, False', 'Jurnal.Scrie', 'mDepRezultat = '):
        if bucata not in inst:
            rele.append('InstaleazaDependinte fara ' + bucata)
    if not (0 <= inst.find('BinderLogica.DependinteMarcate(') < inst.find('.Run "py -3 ')):
        rele.append('InstaleazaDependinte: cu dependinte.ok nu mai porneste Python')
    if any(b in inst for b in ('MsgBox', 'Err.Raise', 'Do While', 'Do Until', 'Sleep ')):
        rele.append('InstaleazaDependinte: fara ferestre, fara asteptare, nu opreste rularea')
    ast = corp('Binder.bas', 'AsteaptaDependinte')
    for bucata in ('If Not Flux.InRulare Then', 'Tastatura.VerificaOprire', 'PompaMesaje', 'DEP_LIMITA_SEC',
                   'DEP_PORNIRE_SEC', 'Interfata.Stare', 'NoteazaDependinte(motiv)'):
        if bucata not in ast:
            rele.append('AsteaptaDependinte fara ' + bucata)
    for functie, apel in (('AsteaptaPython', 'AsteaptaDependinte eticheta'), ('RuleazaPython', 'AsteaptaDependinte "'),
                          ('FaBinder', 'AsteaptaDependinte "')):
        c = corp('Binder.bas', functie)
        if not (0 <= c.find(apel) < c.find('ScrieScript()')):
            rele.append(functie + ': asteapta instalarea din fundal inainte de Python')
    if 'UitaDependintele' not in corp('Binder.bas', 'CampuriCererePdf') or sursa('Ep1.bas').count('Binder.UitaDependintele') != 2:
        rele.append('un pachet lipsa (OCR, mediul EP1) -> urmatorul PORNESTE verifica din nou')
    if '"InstalareAutomata", "DA"' not in sursa('Setari.bas'):
        rele.append('Config fara InstalareAutomata (DA)')
    py = open(os.path.join(AICI, 'binder_spares.py'), encoding='utf-8').read()
    m = re.search(r'^def instaleaza_tesseract\(.*?(?=^def )', py, re.M | re.S)
    corp_py = m.group(0) if m else ''
    if not (0 <= corp_py.find('descarca(TESSERACT_URL') < corp_py.find('ruleaza(comanda_tesseract')):
        rele.append('instaleaza_tesseract: suma SHA-256 verificata inainte de pornirea instalatorului')
    if "__COMPAT_LAYER='RunAsInvoker'" not in corp_py or re.search(r"TESSERACT_SHA256 = '[0-9a-f]{64}'", py) is None:
        rele.append('instaleaza_tesseract: fara administrator, instalator fixat prin SHA-256')
    if "comanda.append('--user')" not in py:
        rele.append('comanda_pip: pip --user (fara administrator)')
    m = re.search(r'^def mod_dependinte\(.*?(?=^def )', py, re.M | re.S)
    corp_py = m.group(0) if m else ''
    if 'paznic(rezultat, limita' not in corp_py or not (0 <= corp_py.find("marcheaza_dependinte(rand[0] == 'OK')")
                                                        < corp_py.find('termina(rand)')):
        rele.append('mod_dependinte: ceasul propriu; dependinte.ok scris inainte de rezultat')
    m = re.search(r"^MARCAJ = '([^']*)'", py, re.M)
    if not m or 'Public Const DEP_MARCAJ As String = "%s"' % m.group(1) not in sursa('BinderLogica.bas'):
        rele.append('MARCAJ (Python) = BinderLogica.DEP_MARCAJ')
    return not rele, rele


def ocr_fara_excel_blocat():
    """v3.93: OCR-ul nu mai tine Excel "Not responding": scriptul porneste fara asteptare, Excel il asteapta cu limita
    (in rulare cu PompaMesaje si OPRESTE), il opreste la timp depasit; scriptul are si propriul ceas. Log-ul are copie
    text scrisa pe loc (ramane dupa End task)."""
    rele = []
    ocr = corp('Binder.bas', 'CampuriCererePdf')
    if 'AsteaptaPython(' not in ocr or 'RuleazaPython(' in ocr or 'OCR_LIMITA_SEC' not in ocr:
        rele.append('CampuriCererePdf: OCR prin AsteaptaPython, cu limita')
    ap = corp('Binder.bas', 'AsteaptaPython')
    for bucata in ('.Run "py -3 ', ', 0, False', 'If Flux.InRulare Then', 'Tastatura.VerificaOprire', 'PompaMesaje',
                   'OpresteScript rezultat', 'limitaSec', 'Interfata.Stare'):
        if bucata not in ap:
            rele.append('AsteaptaPython fara ' + bucata)
    i = ap.find('If Flux.InRulare Then')
    if i < 0 or ap.find('PompaMesaje') < i or ap.find('PompaMesaje') > ap.find('End If', i):
        rele.append('AsteaptaPython: mesajele doar in rulare (Panoul nu porneste altceva intre timp)')
    op = corp('Binder.bas', 'OpresteScript')
    if 'binder_spares.py' not in op or 'On Error Resume Next' not in op or 'FileExists(rezultat)' not in op:
        rele.append('OpresteScript: doar scriptul robotului, doar daca inca lucreaza')
    py = open(os.path.join(AICI, 'binder_spares.py'), encoding='utf-8').read()
    m = re.search(r'^def paznic\(.*?(?=^def )', py, re.M | re.S)
    corp_py = m.group(0) if m else ''
    if 'threading.Timer(limita' not in corp_py or 'os._exit(1)' not in corp_py or ".pid'" not in corp_py:
        rele.append('paznic: ceasul propriu si PID-ul pentru oprire')
    m = re.search(r'^def mod_ocr_ep1\(.*?(?=^def )', py, re.M | re.S)
    if not m or 'paznic(rezultat, limita' not in m.group(0):
        rele.append('mod_ocr_ep1: cu paznic (ceas si PID)')
    scrie = corp('Jurnal.bas', 'Scrie')
    text = corp('Jurnal.bas', 'ScrieInText')
    if 'ScrieInText pas, mesaj, taste' not in scrie or 'For Append' not in text or 'On Error GoTo Gata' not in text:
        rele.append('Jurnal.Scrie: copia text a Log-ului, scrisa pe loc, fara erori')
    return not rele, rele


def eroare_ocr_fara_bucla():
    """v3.94: o eroare OCR blocheaza Excel ("Not Responding") din v3.91: dupa "Resume CurataOcr" handlerul ramane activ,
    iar Err.Raise din curatenie sarea iar in EsecOcr (bucla fara sfarsit). Curatenia pune On Error GoTo 0, motivul intra
    in Log, rezultatul se citeste cu reincercari (antivirusul), OPRESTE nu se pierde in Sabloane.Recunoaste, iar vbalint
    prinde tiparul oriunde."""
    import shutil, subprocess, tempfile
    rele = []
    ocr = corp('Binder.bas', 'CampuriCererePdf')
    i = ocr.find('CurataOcr:')
    if i < 0 or not (i < ocr.find('On Error GoTo 0', i) < ocr.find('Err.Raise nrErr', i)):
        rele.append('CampuriCererePdf: On Error GoTo 0 inainte de Err.Raise din curatenie')
    if 'nu s-a putut citi' not in ocr[i:] or 'Jurnal.Scrie "OCR"' not in ocr[i:]:
        rele.append('CampuriCererePdf: motivul erorii OCR in Log')
    if 'CitesteRezultat(rezultat)' not in corp('Binder.bas', 'AsteaptaPython'):
        rele.append('AsteaptaPython: rezultatul citit cu reincercari')
    if 'If nrErr = ERR_OPRIRE Then Err.Raise ERR_OPRIRE' not in corp('Sabloane.bas', 'Recunoaste'):
        rele.append('Sabloane.Recunoaste: OPRESTE in timpul OCR-ului opreste rularea')
    tmp = tempfile.mkdtemp(prefix='test_vbalint_resume_')
    try:
        open(os.path.join(tmp, 'M1.bas'), 'w', encoding='utf-8').write(
            'Attribute VB_Name = "M1"\nOption Explicit\nPublic Sub P()\n    Dim n As Long\n    On Error GoTo Esec\n'
            '    n = 1 / 0\nCurata:\n    If n <> 0 Then Err.Raise n\n    Exit Sub\nEsec:\n    n = Err.Number\n'
            '    Resume Curata\nEnd Sub\nPublic Sub Q()\n    Dim n As Long\n    On Error GoTo Esec\n    n = 1 / 0\n'
            'Curata:\n    On Error GoTo 0\n    If n <> 0 Then Err.Raise n\n    Exit Sub\nEsec:\n    n = Err.Number\n'
            '    Resume Curata\nEnd Sub\n')
        r = subprocess.run([sys.executable, os.path.join(AICI, 'vbalint.py'), tmp], capture_output=True, text=True)
        out = r.stdout + r.stderr
        if r.returncode == 0 or out.count('Resume Curata') != 1:
            rele.append('vbalint nu prinde (doar) Err.Raise dupa Resume cu handlerul activ: ' + out.strip()[:200])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return not rele, rele


def pt_fara_centru_si_fara_po():
    """v3.95 (notele utilizatorului din 01.12.2026): ZLA3 / SRD si ZLA7 / SSU nu cer centru de cost (nici oprire inainte
    de SAP, nici blocul Centru cost din antet); un formular PT fara PO (alta combinatie decat ZLA8 / SAN) nu se mai
    opreste: avertisment Da / Nu de 60 s, Da sau niciun clic = Purch. Order No. gol, Nu = oprire inainte de SAP.
    v4.11: si ZLA7 / SWP fara centru de cost; la ZLA7 / SWP Purch. Order No. = referinta din H75 (REFERINTA_PT)."""
    rele = []
    if 'SablonLogica.FaraCentruCombinatiePt(val, text)' not in corp('Sabloane.bas', 'LipsaCentruCostPt'):
        rele.append('LipsaCentruCostPt: ZLA3 / SRD si ZLA7 / SSU nu cer J35')
    iu = corp('Sabloane.bas', 'InlocuiesteUna')
    i = iu.find('"CENTRU_ANTET_PT"')
    if i < 0 or not (i < iu.find('FaraCentruPtCurenta()', i) < iu.find('SablonLogica.CentruCostPt', i)):
        rele.append('CENTRU_ANTET_PT gol la ZLA3 / SRD si ZLA7 / SSU (blocul Centru cost se sare)')
    pa = corp('Sabloane.bas', 'ProblemaAlternativa')
    j = iu.find('"REFERINTA_PT"')
    if '"REFERINTA_PT"' not in pa or 'ReferintaInLocDePoPtCurenta()' not in pa or j < 0 \
            or 'ReferintaInLocDePoPtCurenta()' not in iu[j:j + 300]:
        rele.append('REFERINTA_PT (v4.11): doar la ZLA7 / SWP, in ProblemaAlternativa si InlocuiesteUna')
    if 'SablonLogica.ReferintaInLocDePoPt(val, text)' not in corp('Sabloane.bas', 'ReferintaInLocDePoPtCurenta'):
        rele.append('ReferintaInLocDePoPtCurenta: combinatia din Auftragsart+Auftragsgrund')
    if 'Not mPoLipsaPtAcceptat' not in corp('Sabloane.bas', 'ProblemaAlternativa'):
        rele.append('PO_OPTIONAL_PT acceptat dupa avertisment')
    if 'mPoLipsaPtAcceptat = False' not in corp('Sabloane.bas', 'Reseteaza'):
        rele.append('acceptarea fara PO se uita la o recunoastere noua')
    pl = corp('Sabloane.bas', 'PoLipsaPt')
    if '"|PO_OPTIONAL_PT}"' not in pl or pl.count('ProblemaValoare(valoare)') != 2 or 'mPoLipsaPtAcceptat = vechi' not in pl:
        rele.append('PoLipsaPt: doar Purch. Order No. care ar trece dupa acceptare')
    vf = corp('Flux.bas', 'VerificaFormular')
    j = vf.find('Sabloane.PoLipsaPt(')
    k = vf.find('"Pasii scriu in SAP valori din formular care lipsesc:"')
    a = vf.find('AvertizarePoLipsaPt pasFaraPo')
    if not (0 <= j < k < a):
        rele.append('VerificaFormular: celelalte lipsuri opresc inainte de avertismentul fara PO')
    av = corp('Flux.bas', 'AvertizarePoLipsaPt')
    if ('Tichete.IntrebareCuTimp(' not in av or 'SablonLogica.SECUNDE_FARA_PO_PT' not in av
            or 'If raspuns = vbNo Then' not in av or 'Sabloane.AcceptaPoLipsaPt' not in av or 'MsgBox' in av):
        rele.append('AvertizarePoLipsaPt: Da / Nu cu timp limita, Nu opreste, altfel campul ramane gol')
    if 'Public Const SECUNDE_FARA_PO_PT As Long = 60' not in sursa('SablonLogica.bas'):
        rele.append('avertismentul fara PO dureaza 60 s')
    return not rele, rele


def pt_zla3_srd_fara_scb():
    """v4.06 (tichetul din 02.12.2026): la ZLA3 / SRD SAP pune singur SCB Ind. (549) si Reason for Pmnt nu mai e camp
    de scris, deci tastele de intoarcere numarate din SCB Ind. ajungeau in alt loc. Robotul nu scrie SCB Ind.: SCB_PT
    e gol (blocul SCB se sare), FARA_SCB_PT e DA (Conditions il deschide blocul Fara SCB), iar Log-ul spune de ce.
    v4.07: la fel pentru clientul 763144 cu ZLA3 / SGK (clientul din formular, ca la Sold-To).
    v4.08: la fel cand Kundesitz (G12) e Inland: SCB Ind. e gri in SAP la clientii din Germania."""
    import csv
    rele = []
    iu = corp('Sabloane.bas', 'InlocuiesteUna')
    i = iu.find('"SCB_PT"')
    if i < 0 or '"FARA_SCB_PT"' not in iu[i:i + 200] or not (i < iu.find('SablonLogica.ScbPt(FaraScbPt()', i)):
        rele.append('InlocuiesteUna: SCB_PT / FARA_SCB_PT dupa FaraScbPt (ZLA3 / SRD)')
    if 'MotivFaraScbPtCurent()' not in corp('Sabloane.bas', 'FaraScbPt'):
        rele.append('Sabloane.FaraScbPt: dupa MotivFaraScbPtCurent')
    if 'SablonLogica.MotivFaraScbPt(val, text, ClientPt(), KundesitzPt())' not in corp('Sabloane.bas', 'MotivFaraScbPtCurent'):
        rele.append('Sabloane.MotivFaraScbPtCurent: combinatia, clientul (v4.07) si Kundesitz (v4.08)')
    if 'ValoareCamp(CAMP_KUNDESITZ' not in corp('Sabloane.bas', 'KundesitzPt'):
        rele.append('Sabloane.KundesitzPt: Kundesitz din formular')
    m = re.search(r'Private Const CAMP_KUNDESITZ As String = "([^"]*)"', sursa('Sabloane.bas'))
    for sab in ('PPT', 'PPT_EN', 'PPT_PTDE'):
        with open(os.path.join(AICI, 'sabloane_livrate', sab + '.tsv'), encoding='utf-8') as f:
            campuri = [r.split('\t')[4] for r in f if r.split('\t')[1:2] == ['CAMP']]
        if not m or m.group(1) not in campuri:
            rele.append('campul Kundesitz lipseste din sablonul %s' % sab)
    if 'InlocuiesteCampuri(CLIENT_PT)' not in corp('Sabloane.bas', 'ClientPt'):
        rele.append('Sabloane.ClientPt: Sold-To din formular')
    ep = corp('Flux.bas', 'ExecutaPas')
    if '"|SCB_PT}"' not in ep or 'Sabloane.MotivFaraScbPtCurent()' not in ep:
        rele.append('Log: DACA SCB sarit (ZLA3 / SRD, client fara SCB) spune motivul')
    with open(os.path.join(AICI, 'pasi_livrate', 'PT.tsv'), encoding='utf-8') as f:
        pt = [r for r in csv.reader(f, delimiter='\t') if r and r[0].isdigit()]
    # v4.07: clientul pentru regula SCB = aceleasi variante ca pasul Sold-To din PT.tsv
    m = re.search(r'Private Const CLIENT_PT As String = "([^"]*)"', sursa('Sabloane.bas'))
    sold_to = [r[6] for r in pt if r[5] == 'TEXT' and r[6].startswith('{F:AG-Nr}')]
    if not m or sold_to != [m.group(1)]:
        rele.append('CLIENT_PT = valoarea pasului Sold-To din PT.tsv -> %r / %r' % (m and m.group(1), sold_to))
    vals = [r[6] for r in pt if 'LZB-Kennzeichen' in r[6]]
    if vals != ['{F:LZB-Kennzeichen (1)|SCB_PT}'] * 2 + ['{F:LZB-Kennzeichen (1)|FARA_SCB_PT}']:
        rele.append('PT.tsv: SCB si Fara SCB cu SCB_PT / FARA_SCB_PT -> %r' % vals)
    return not rele, rele


def contracts_team_ep1_legat():
    """v3.96: ContractsTeam_EP1 (VO Invoice Request Form al echipei Contracts Team, DCS UK / ROI) pe EP1: binder /
    atasare / share, moneda din semnul sumelor si contul G/L dupa ea, fara PO (Text din F-22 si sfarsitul
    corespondentei = Any other details, C41), Credit / moneda / Net + VAT = Gross verificate inainte de SAP, numarul in C3."""
    import csv
    rele = []
    if 'Public Const SABLON_CONTRACTS As String = "ContractsTeam_EP1"' not in sursa('Binder.bas'):
        rele.append('lipseste Binder.SABLON_CONTRACTS = "ContractsTeam_EP1"')
    if 'SABLON_CONTRACTS' not in corp('Binder.bas', 'EsteSablonEp1'):
        rele.append('Binder.EsteSablonEp1 fara ContractsTeam_EP1')
    if 'CompleteazaContractsTeam ws' not in corp('Sabloane.bas', 'CautaSablon'):
        rele.append('CautaSablon nu completeaza ContractsTeam_EP1')
    ct = corp('Sabloane.bas', 'CompleteazaContractsTeam')
    for bucata, ce in (('Ep1Logica.MonedaDinFormat(', 'moneda din formatul sumelor'),
                       ('Ep1Logica.ContGlContractsTeam(cod)', 'contul G/L dupa moneda'),
                       ('"Any Other Details"', 'Any other details obligatoriu'),
                       ('VerificaFoiInvoiceCredit ws', 'foaia Credit verificata')):
        if bucata not in ct:
            rele.append('CompleteazaContractsTeam: ' + ce)
    if 'VerificaFoiInvoiceCredit ws' not in corp('Sabloane.bas', 'CompleteazaJackR'):
        rele.append('CompleteazaJackR: foaia Credit verificata')
    if 'Not EsteContractsTeam()' not in corp('Sabloane.bas', 'ProblemaJackR'):
        rele.append('ProblemaJackR nu verifica ContractsTeam_EP1 (moneda, Net + VAT = Gross)')
    if 'EsteContractsTeam()' not in corp('Sabloane.bas', 'EsteFacturaSimpla'):
        rele.append('EsteFacturaSimpla fara ContractsTeam_EP1 (factura PDF simpla)')
    dc = corp('Sabloane.bas', 'DesparteCamp')
    if 'EsteContractsTeam()' not in dc or '"Any Other Details"' not in dc or '"STANGA:49"' not in dc or '"STANGA:50"' in dc:
        rele.append('DesparteCamp: TEXT_PO_EP1 la ContractsTeam_EP1 / JosefE_EP1 = Any other details / descrierea, ' +
                    'cel mult 49 de caractere (50 umplu caseta Text si SAP sare singur in PstKy, v3.99)')
    ts = corp('Sabloane.bas', 'TextSparesFormular')
    if 'd(7) = TextCamp("Any Other Details")' not in ts or 'Ep1Logica.TextJackR(TextCamp("Contact Name at Company"), d, n)' not in ts:
        rele.append('TextSparesFormular: Any other details la sfarsitul corespondentei')
    if 'Not Sabloane.EsteContractsTeam()' not in corp('Flux.bas', 'VerificaFormular'):
        rele.append('VerificaFormular: ContractsTeam_EP1 nu cere PO')
    if 'Sabloane.EsteContractsTeam()' not in corp('Ep1.bas', 'BinderFinal'):
        rele.append('BinderFinal: numarul facturii in C3 la ContractsTeam_EP1')
    tsv = os.path.join(AICI, 'sabloane_livrate', 'CONTRACTSTEAM_EP1.tsv')
    randuri = [r for r in csv.reader(open(tsv, encoding='utf-8'), delimiter='\t')][1:] if os.path.exists(tsv) else []
    sab = [r for r in randuri if r[1] == 'SABLON']
    campuri = {r[4]: r[3] for r in randuri if r[1] == 'CAMP'}
    if not sab or sab[0][0] != 'ContractsTeam_EP1' or sab[0][2] != 'Invoice' or sab[0][6] != 'EP1':
        rele.append('CONTRACTSTEAM_EP1.tsv: SABLON ContractsTeam_EP1, foaia Invoice, sistemul EP1')
    for nume, adr in (('Customer Number', 'C8'), ('General Ledger Code', 'C20'), ('Currency', 'C24'), ('Net', 'C25'),
                      ('VAT', 'C26'), ('Gross', 'C27'), ('Any Other Details', 'C41'), ('Invoice Number', 'C3')):
        if campuri.get(nume) != adr:
            rele.append('CONTRACTSTEAM_EP1.tsv: %s in %s' % (nume, adr))
    if not any(r[1] == 'ETICHETA' and r[3] == 'B26' and r[4] == 'VAT (UK @ 20% ROI @ 23%)' for r in randuri):
        rele.append('CONTRACTSTEAM_EP1.tsv: eticheta B26 cu procentele (o deosebeste de JackR_EP1)')
    return not rele, rele


def contracts_team_cont_din_descriere():
    """v3.97: la ContractsTeam_EP1 cu tichet, Account number din Description-ul tichetului se compara cu Account
    Number din formular (C8) dupa recunoastere, inainte de aprobarea ServiceNow, binder si SAP: alt cont sau mai
    multe conturi = ERR_CONFIG (in lista tichetul se sare); C8 fara numar = contul din Description."""
    rele = []
    fd = corp('Flux.bas', 'FormularDescarcat')
    i_jr, i_ct, i_ap = fd.find('VerificaJackR'), fd.find('VerificaContContractsTeam pas'), fd.find('AprobareServiceNow(')
    if i_ct < 0:
        rele.append('FormularDescarcat nu verifica Account number din Description (ContractsTeam_EP1)')
    elif not (0 <= i_jr < i_ct < i_ap):
        rele.append('VerificaContContractsTeam trebuie dupa VerificaJackR si inainte de AprobareServiceNow')
    if i_ct >= 0 and 'Sabloane.EsteContractsTeam()' not in fd[max(0, i_ct - 300):i_ct]:
        rele.append('VerificaContContractsTeam doar la ContractsTeam_EP1')
    vc = corp('Flux.bas', 'VerificaContContractsTeam')
    for bucata, ce in (('Tichete.DescriereSiAtasamente mTichetSysId', 'Description-ul tichetului'),
                       ('Ep1Logica.ConturiDinDescriere(descriere)', 'conturile din Description'),
                       ('Sabloane.TextCampFormular("Customer Number")', 'Account Number din formular (C8)'),
                       ('Ep1Logica.ProblemaContDescriere(conturi, c8)', 'comparatia'),
                       ('Err.Raise ERR_CONFIG', 'oprirea tichetului (in lista: urmatorul tichet)'),
                       ('Sabloane.SeteazaClient cont', 'contul din Description cand C8 nu are numar')):
        if bucata not in vc:
            rele.append('VerificaContContractsTeam: ' + ce)
    return not rele, rele


VERIFICARI = [
    ('culori_ca_in_spec', culori_ca_in_spec),
    ('aranjarea_nu_ruleaza_in_rulare', aranjarea_nu_ruleaza_in_rulare),
    ('module_ascii', module_ascii),
    ('cai_de_rulare_fara_focus', cai_de_rulare_fara_focus),
    ('licenta_se_scoate', licenta_se_scoate),
    ('asteptare_rara', asteptare_rara),
    ('oprirea_si_progresul_in_flux', oprirea_si_progresul_in_flux),
    ('concentrare_se_restaureaza', concentrare_se_restaureaza),
    ('supraveghere_marime', supraveghere_marime),
    ('concentrare_nu_se_schimba_in_rulare', concentrare_nu_se_schimba_in_rulare),
    ('concentrare_din_registru', concentrare_din_registru),
    ('butoane_cu_tratare_erori', butoane_cu_tratare_erori),
    ('etichete_segmente_la_locul_lor', etichete_segmente_la_locul_lor),
    ('tichet_ales_nu_in_rulare', tichet_ales_nu_in_rulare),
    ('binder_spares_legat', binder_spares_legat),
    ('mod_real_fara_intrebare', mod_real_fara_intrebare),
    ('valori_implicite_v346', valori_implicite_v346),
    ('sistem_activ_gol', sistem_activ_gol),
    ('sistemul_ales_se_scrie_si_cand_e_gol', sistemul_ales_se_scrie_si_cand_e_gol),
    ('sablon_mobil_muta_campurile', sablon_mobil_muta_campurile),
    ('tichet_ales_rearanjeaza', tichet_ales_rearanjeaza),
    ('proba_tichet_scrie_eroarea_in_log', proba_tichet_scrie_eroarea_in_log),
    ('valori_ep1_rezolvate', valori_ep1_rezolvate),
    ('cod_tva_inainte_de_sap', cod_tva_inainte_de_sap),
    ('sabloane_text_spares', sabloane_text_spares),
    ('editor_stie_valorile_ep1', editor_stie_valorile_ep1),
    ('actiuni_ep1_in_flux', actiuni_ep1_in_flux),
    ('credit_limit_fara_enter_pe_ecran', credit_limit_fara_enter_pe_ecran),
    ('factura_din_outlook', factura_din_outlook),
    ('binder_final_g6', binder_final_g6),
    ('inchidere_ataseaza_si_copiaza', inchidere_ataseaza_si_copiaza),
    ('tichete_ep1', tichete_ep1),
    ('config_si_meniu_ep1', config_si_meniu_ep1),
    ('fara_cai_de_retea_in_proiect', fara_cai_de_retea_in_proiect),
    ('nume_locale_nu_ascund_module', nume_locale_nu_ascund_module),
    ('cod_tva_intrebat_o_data', cod_tva_intrebat_o_data),
    ('formularul_deschis_ca_si_copie', formularul_deschis_ca_si_copie),
    ('factura_mail_erori_corecte', factura_mail_erori_corecte),
    ('credit_limit_asteapta_sap', credit_limit_asteapta_sap),
    ('atasari_fara_dubluri', atasari_fara_dubluri),
    ('dosar_tichet_dupa_factura', dosar_tichet_dupa_factura),
    ('spares_tabel_lung', spares_tabel_lung),
    ('spares_subsol_pe_langa', spares_subsol_pe_langa),
    ('share_negales_in_log', share_negales_in_log),
    ('chargeable_ep1_legat', chargeable_ep1_legat),
    ('jackr_ep1_legat', jackr_ep1_legat),
    ('diagnostic_aprobare_doar_citire', diagnostic_aprobare_doar_citire),
    ('sentry_doar_citire', sentry_doar_citire),
    ('sentry_procesare_sigura', sentry_procesare_sigura),
    ('taburi_vechi_inchise', taburi_vechi_inchise),
    ('driver_ascuns', driver_ascuns),
    ('lista_tichete_clipboard_si_vbalint', lista_tichete_clipboard_si_vbalint),
    ('opreste_fara_ascundere_stare_si_vbalint', opreste_fara_ascundere_stare_si_vbalint),
    ('instalare_automata_la_porneste', instalare_automata_la_porneste),
    ('ocr_fara_excel_blocat', ocr_fara_excel_blocat),
    ('eroare_ocr_fara_bucla', eroare_ocr_fara_bucla),
    ('pt_fara_centru_si_fara_po', pt_fara_centru_si_fara_po),
    ('pt_zla3_srd_fara_scb', pt_zla3_srd_fara_scb),
    ('contracts_team_ep1_legat', contracts_team_ep1_legat),
    ('contracts_team_cont_din_descriere', contracts_team_cont_din_descriere),
]

if __name__ == '__main__':
    esuate = 0
    for nume, f in VERIFICARI:
        ok, detalii = f()
        print(('OK    ' if ok else 'ESUAT ') + nume + ('' if ok else '   ' + str(detalii)[:300]))
        esuate += 0 if ok else 1
    print('TOATE TESTELE AU TRECUT' if esuate == 0 else '%d TESTE AU ESUAT' % esuate)
    sys.exit(1 if esuate else 0)
