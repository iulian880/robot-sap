"""Ritmul dupa SAP (v3.98) in LibreOffice Basic: regulile pure din RitmLogica (ce taste sunt locale, cand e gata
SAP cu o tasta, VERIFICA: valoarea, blocul de reluat, compararea campului, rezumatul pentru Log), plus cateva
verificari statice: SapRitm nu trimite taste, Tastatura si SapNavigare il folosesc, modulele sunt in build.
    python3 tools/test_ritm_logica.py
"""
import os, re, sys, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(AICI, '..', 'vba')
OUT = os.path.join(tempfile.gettempdir(), 'robot_sap_test_ritm.txt')

CAZURI = [  # (nume, expresie Basic, asteptat)
    # tastele locale (doar in ecran) si cele care pot trimite ecranul la server
    ('TastaLocala TAB', 'CStr(RitmLogica.TastaLocala("TAB"))', 'True'),
    ('TastaLocala TAB*9', 'CStr(RitmLogica.TastaLocala("TAB*9"))', 'True'),
    ('TastaLocala ctrl+tab*2 (litere mici)', 'CStr(RitmLogica.TastaLocala(" ctrl+tab*2 "))', 'True'),
    ('TastaLocala SHIFT+TAB', 'CStr(RitmLogica.TastaLocala("SHIFT+TAB"))', 'True'),
    ('TastaLocala URMATORUL', 'CStr(RitmLogica.TastaLocala("URMATORUL"))', 'True'),
    ('TastaLocala CTRL+A', 'CStr(RitmLogica.TastaLocala("CTRL+A"))', 'True'),
    ('TastaLocala CTRL+/ (caseta de comanda)', 'CStr(RitmLogica.TastaLocala("CTRL+/"))', 'True'),
    ('TastaLocala o cifra tastata', 'CStr(RitmLogica.TastaLocala("7"))', 'True'),
    ('TastaLocala ENTER -> nu (server)', 'CStr(RitmLogica.TastaLocala("ENTER"))', 'False'),
    ('TastaLocala F8 -> nu', 'CStr(RitmLogica.TastaLocala("F8"))', 'False'),
    ('TastaLocala CTRL+S -> nu (salveaza)', 'CStr(RitmLogica.TastaLocala("CTRL+S"))', 'False'),
    ('TastaLocala DOWN -> nu (tabele, liste)', 'CStr(RitmLogica.TastaLocala("DOWN"))', 'False'),
    ('TastaLocala SHIFT+F9 -> nu', 'CStr(RitmLogica.TastaLocala("SHIFT+F9"))', 'False'),
    ('TastaLocala gol -> nu', 'CStr(RitmLogica.TastaLocala(""))', 'False'),
    ('SecventaLocala CTRL+TAB*2 TAB', 'CStr(RitmLogica.SecventaLocala("CTRL+TAB*2 TAB"))', 'True'),
    ('SecventaLocala URMATORUL TAB CTRL+A', 'CStr(RitmLogica.SecventaLocala("URMATORUL  TAB CTRL+A"))', 'True'),
    ('SecventaLocala TAB ENTER -> nu', 'CStr(RitmLogica.SecventaLocala("TAB ENTER"))', 'False'),
    ('SecventaLocala gol -> nu', 'CStr(RitmLogica.SecventaLocala("  "))', 'False'),
    # cat lucreaza SAP
    ('ProcentOcupat 1 ms din 2', 'CStr(RitmLogica.ProcentOcupat(1000000, 2, 1000000))', '0.5'),
    ('ProcentOcupat fara calibrare -> 0', 'CStr(RitmLogica.ProcentOcupat(1000000, 2, 0))', '0'),
    ('ProcentOcupat 0 ms -> 0', 'CStr(RitmLogica.ProcentOcupat(1000000, 0, 1000000))', '0'),
    ('PRAG_OCUPAT 5%', 'CStr(RitmLogica.PRAG_OCUPAT)', '0.05'),
    ('LinisteEcranLocal: 100 sub 300', 'CStr(RitmLogica.LinisteEcranLocal(300, 100))', '100'),
    ('LinisteEcranLocal: 0 -> LinisteEcranMs', 'CStr(RitmLogica.LinisteEcranLocal(300, 0))', '300'),
    ('LinisteEcranLocal: mai mare -> LinisteEcranMs', 'CStr(RitmLogica.LinisteEcranLocal(300, 500))', '300'),
    ('LinisteTasta din Config', 'CStr(RitmLogica.LinisteTasta(30, False))', '30'),
    ('LinisteTasta 0 -> implicit 30', 'CStr(RitmLogica.LinisteTasta(0, False))', '30'),
    ('LinisteTasta prudent: cel putin 100', 'CStr(RitmLogica.LinisteTasta(30, True))', '100'),
    ('LinisteTasta prudent: de 3 ori', 'CStr(RitmLogica.LinisteTasta(60, True))', '180'),
    # StareTasta(msDeLaTasta, msLiniste, msFereastra, aLucrat, linisteMs, maxMs)
    ('StareTasta: a lucrat, apoi liniste -> GATA', 'RitmLogica.StareTasta(80, 35, 80, True, 30, 3000)', 'GATA'),
    ('StareTasta: lucreaza inca -> ASTEAPTA', 'RitmLogica.StareTasta(80, 10, 80, True, 30, 3000)', 'ASTEAPTA'),
    ('StareTasta: lista de istoric tocmai s-a inchis -> ASTEAPTA', 'RitmLogica.StareTasta(80, 50, 10, True, 30, 3000)', 'ASTEAPTA'),
    ('StareTasta: tasta inca in coada (n-a lucrat) -> ASTEAPTA', 'RitmLogica.StareTasta(100, 100, 100, False, 30, 3000)', 'ASTEAPTA'),
    ('StareTasta: n-a lucrat deloc 250 ms -> GATA_FARA_LUCRU', 'RitmLogica.StareTasta(260, 260, 260, False, 30, 3000)', 'GATA_FARA_LUCRU'),
    ('StareTasta: peste limita -> LIMITA', 'RitmLogica.StareTasta(3000, 0, 0, True, 30, 3000)', 'LIMITA'),
    ('StareTasta: limita 0 -> implicit 3000', 'RitmLogica.StareTasta(2999, 0, 0, True, 30, 0)', 'ASTEAPTA'),
    ('StareTasta: prudent (100 ms) -> inca ASTEAPTA', 'RitmLogica.StareTasta(200, 60, 200, True, 100, 3000)', 'ASTEAPTA'),
    # VERIFICA
    ('DesparteVerifica cu RELUARE', 'Desparte("{F:Customer Number}|RELUARE:F-22")', 'True|{F:Customer Number}|F-22'),
    ('DesparteVerifica fara RELUARE', 'Desparte(" {F:Customer Number} ")', 'True|{F:Customer Number}|'),
    ('DesparteVerifica reluare litere mici', 'Desparte("{F:A}|reluare: F-22 ")', 'True|{F:A}|F-22'),
    ('DesparteVerifica | din {F:camp|forma} ramane', 'Desparte("{F:Gross|0.00}")', 'True|{F:Gross|0.00}|'),
    ('DesparteVerifica RELUARE fara bloc -> gresit', 'Desparte("{F:A}|RELUARE:")', 'False|{F:A}|'),
    ('DesparteVerifica doar RELUARE -> gresit', 'Desparte("|RELUARE:F-22")', 'False||F-22'),
    ('DesparteVerifica gol -> gresit', 'Desparte("")', 'False||'),
    ('ComparaCamp aceeasi valoare', 'RitmLogica.ComparaCamp("66100001", "66100001")', 'OK'),
    ('ComparaCamp spatii si CRLF din clipboard', 'RitmLogica.ComparaCamp("66100001", " 66100001" & Chr(13) & Chr(10))', 'OK'),
    ('ComparaCamp litere mici (SAP face majuscule)', 'RitmLogica.ComparaCamp("gbp", "GBP")', 'OK'),
    ('ComparaCamp spatiu NBSP', 'RitmLogica.ComparaCamp("A B", "A" & ChrW(160) & "B")', 'OK'),
    ('ComparaCamp litere pierdute -> PARTIAL', 'RitmLogica.ComparaCamp("66100001", "661")', 'PARTIAL'),
    ('ComparaCamp alt camp (coada valorii) -> ALTUL', 'RitmLogica.ComparaCamp("66100001", "00001")', 'ALTUL'),
    ('ComparaCamp camp gol -> ALTUL', 'RitmLogica.ComparaCamp("66100001", "")', 'ALTUL'),
    ('ComparaCamp mai lung -> ALTUL', 'RitmLogica.ComparaCamp("6610", "66100001")', 'ALTUL'),
    ('ComparaCamp asteptat gol -> ALTUL', 'RitmLogica.ComparaCamp("", "")', 'ALTUL'),
    ('PasReluabil TASTE', 'CStr(RitmLogica.PasReluabil("TASTE", "SAP", ""))', 'True'),
    ('PasReluabil ASTEAPTA_LISTA', 'CStr(RitmLogica.PasReluabil(" asteapta_lista ", "-", ""))', 'True'),
    ('PasReluabil cu Creeaza -> nu', 'CStr(RitmLogica.PasReluabil("TASTE", "SAP", "FACTURA"))', 'False'),
    ('PasReluabil in browser -> nu', 'CStr(RitmLogica.PasReluabil("TASTE", "WEB", ""))', 'False'),
    ('PasReluabil CITESTE -> nu', 'CStr(RitmLogica.PasReluabil("CITESTE", "SAP", ""))', 'False'),
    ('PasReluabil ASTEAPTA_FISIER -> nu', 'CStr(RitmLogica.PasReluabil("ASTEAPTA_FISIER", "-", ""))', 'False'),
    ('PasReluabil CREDIT_LIMIT -> nu', 'CStr(RitmLogica.PasReluabil("CREDIT_LIMIT", "-", ""))', 'False'),
    ('TextCititLog gol', 'RitmLogica.TextCititLog(" ")', '(gol)'),
    ('TextCititLog scurt', 'RitmLogica.TextCititLog("612")', "'612'"),
    ('TextCititLog lung taiat la 40', 'RitmLogica.TextCititLog(String(50, "x"))', "'" + 'x' * 40 + "...'"),
    # rezumatul pentru Log
    ('RezumatRitm totul scurt -> nimic', 'RitmLogica.RezumatRitm(5, 120, "TAB", 0, 0, 250)', ''),
    ('RezumatRitm fara taste -> nimic', 'RitmLogica.RezumatRitm(0, 900, "", 0, 0, 250)', ''),
    ('RezumatRitm o tasta lunga', 'RitmLogica.RezumatRitm(4, 1250, "CTRL+TAB", 0, 0, 250)',
     'ritm SAP: 4 taste, cel mai lung 1.25 s (dupa CTRL+TAB)'),
    ('RezumatRitm limita si fara lucru', 'RitmLogica.RezumatRitm(1, 3000, "text", 1, 1, 250)',
     'ritm SAP: 1 tasta, cel mai lung 3.00 s (dupa text); 1 peste limita (SAP lent); 1 fara lucru vazut la SAP'),
    # v4.01: pauza dintre tichetele unei liste (Config PauzaIntreTicheteSec)
    ('PauzaIntreTichete 1', 'CStr(RitmLogica.PauzaIntreTichete("1"))', '1'),
    ('PauzaIntreTichete 0 = fara pauza', 'CStr(RitmLogica.PauzaIntreTichete(" 0 "))', '0'),
    ('PauzaIntreTichete gol -> 1', 'CStr(RitmLogica.PauzaIntreTichete(""))', '1'),
    ('PauzaIntreTichete text -> 1', 'CStr(RitmLogica.PauzaIntreTichete("abc"))', '1'),
    ('PauzaIntreTichete negativ -> 0', 'CStr(RitmLogica.PauzaIntreTichete("-3"))', '0'),
    ('PauzaIntreTichete peste 60 -> 60', 'CStr(RitmLogica.PauzaIntreTichete("600"))', '60'),
    ('PauzaIntreTichete 5 (ca inainte)', 'CStr(RitmLogica.PauzaIntreTichete("5"))', '5'),
    ('PAUZA_TICHETE_IMPLICITA 1', 'CStr(RitmLogica.PAUZA_TICHETE_IMPLICITA)', '1'),
    # v4.03: serverul SAP din contoarele I/O ale SAP Logon
    ('ModServer gol -> MASOARA', 'RitmLogica.ModServer("")', 'MASOARA'),
    ('ModServer da -> DA', 'RitmLogica.ModServer(" da ")', 'DA'),
    ('ModServer NU', 'RitmLogica.ModServer("NU")', 'NU'),
    ('ModServer altceva -> MASOARA', 'RitmLogica.ModServer("poate")', 'MASOARA'),
    ('RaspunsServer trimis + primit', 'CStr(RitmLogica.RaspunsServer(2, 3500))', 'True'),
    ('RaspunsServer doar trimis -> nu', 'CStr(RitmLogica.RaspunsServer(1, 900))', 'False'),
    ('RaspunsServer fara octeti -> nu', 'CStr(RitmLogica.RaspunsServer(4, 0))', 'False'),
    ('ServerLinistit raspuns + 300 ms', 'CStr(RitmLogica.ServerLinistit(True, 320, 300))', 'True'),
    ('ServerLinistit I/O de 100 ms -> nu', 'CStr(RitmLogica.ServerLinistit(True, 100, 300))', 'False'),
    ('ServerLinistit fara raspuns -> nu', 'CStr(RitmLogica.ServerLinistit(False, 5000, 300))', 'False'),
    ('ServerLinistit liniste 0 -> nu', 'CStr(RitmLogica.ServerLinistit(True, 5000, 0))', 'False'),
    ('TextServer raspuns', 'RitmLogica.TextServer("ENTER", 0.35, 0.42, 1.6, 3, 9216, 1, 512, 2, 2048)',
     'server dupa ENTER: raspuns la 0.35 s, ultima I/O la 0.42 s, acum 1.60 s (alte I/O +3 / 9.0 KB; citiri +1 / 512 B; scrieri +2 / 2.0 KB)'),
    ('TextServer fara I/O', 'RitmLogica.TextServer("F8", -1, 0, 1, 0, 0, 0, 0, 0, 0)',
     'server dupa F8: niciun raspuns vazut, fara I/O, acum 1.00 s (alte I/O +0 / 0 B; citiri +0 / 0 B; scrieri +0 / 0 B)'),
    # v4.12: ASTEAPTA_SCHIMBARE cu MIN:<px> si FARA_SCB:<bloc> (SCB Ind. gri: Conditions nu s-a deschis)
    ('OptiuniAsteptare liniste|rezerva', 'Optiuni("500|2000")', 'True|500|2000||0|'),
    ('OptiuniAsteptare doar liniste', 'Optiuni(" 800 ")', 'True|800|0||0|'),
    ('OptiuniAsteptare gol', 'Optiuni("")', 'True|0|0||0|'),
    ('OptiuniAsteptare popup', 'Optiuni("1500|0|Partner selection")', 'True|1500|0|Partner selection|0|'),
    ('OptiuniAsteptare popup cu rezerva -> gresit', 'Optiuni("1500|200|Partner selection")', 'False'),
    ('OptiuniAsteptare MIN', 'Optiuni("500|2000|MIN:10000")', 'True|500|2000||10000|'),
    ('OptiuniAsteptare MIN + FARA_SCB (litere mici)', 'Optiuni("500|2000| min:10000 |fara_scb: VA01 ")', 'True|500|2000||10000|VA01'),
    ('OptiuniAsteptare MIN fara rezerva -> gresit', 'Optiuni("500|0|MIN:10000")', 'False'),
    ('OptiuniAsteptare FARA_SCB fara MIN -> gresit', 'Optiuni("500|2000|FARA_SCB:VA01")', 'False'),
    ('OptiuniAsteptare MIN fara numar -> gresit', 'Optiuni("500|2000|MIN:mult")', 'False'),
    ('OptiuniAsteptare MIN:0 -> gresit', 'Optiuni("500|2000|MIN:0")', 'False'),
    ('OptiuniAsteptare FARA_SCB fara bloc -> gresit', 'Optiuni("500|2000|MIN:10000|FARA_SCB:")', 'False'),
    ('OptiuniAsteptare MIN de doua ori -> gresit', 'Optiuni("500|2000|MIN:1|MIN:2")', 'False'),
    ('OptiuniAsteptare liniste ne-numar -> gresit', 'Optiuni("abc|2000")', 'False'),
    ('OptiuniAsteptare popup dupa MIN -> gresit', 'Optiuni("500|2000|MIN:10000|Partner selection")', 'False'),
    ('SchimbareSubMinim 3128 < 10000 (mesaj de eroare jos)', 'CStr(RitmLogica.SchimbareSubMinim(3128, 10000, "liniste"))', 'True'),
    ('SchimbareSubMinim 808 la rezerva', 'CStr(RitmLogica.SchimbareSubMinim(808, 10000, "rezerva"))', 'True'),
    ('SchimbareSubMinim 49552 (tab deschis) -> nu', 'CStr(RitmLogica.SchimbareSubMinim(49552, 10000, "liniste"))', 'False'),
    ('SchimbareSubMinim nemasurat (-1) -> nu', 'CStr(RitmLogica.SchimbareSubMinim(-1, 10000, "liniste"))', 'False'),
    ('SchimbareSubMinim alta fereastra -> nu', 'CStr(RitmLogica.SchimbareSubMinim(500, 10000, "fereastra"))', 'False'),
    ('SchimbareSubMinim fara MIN -> nu', 'CStr(RitmLogica.SchimbareSubMinim(0, 0, "liniste"))', 'False'),
]

cod = ['Option VBASupport 1', 'Option Explicit', '',
       'Private Function Desparte(ByVal s As String) As String',
       '    Dim a As String, b As String, ok As Boolean',
       '    ok = RitmLogica.DesparteVerifica(s, a, b)',
       '    Desparte = CStr(ok) & "|" & a & "|" & b',
       'End Function', '',
       'Private Function Optiuni(ByVal s As String) As String',
       '    Dim l As Long, r As Long, m As Long, p As String, b As String',
       '    If Not RitmLogica.OptiuniAsteptare(s, l, r, p, m, b) Then',
       '        Optiuni = "False"',
       '    Else',
       '        Optiuni = "True|" & l & "|" & r & "|" & p & "|" & m & "|" & b',
       '    End If',
       'End Function', '',
       'Sub Main()', '    Dim f As Integer', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT),
       '    On Error Resume Next']
for nume, expr, _ in CAZURI:
    cod += ['    Err.Clear', '    Print #f, %s & Chr(9) & %s' % (vb(nume), expr),
            '    If Err.Number <> 0 Then Print #f, %s & Chr(9) & "EROARE " & Err.Description' % vb(nume)]
cod += ['    Close #f', 'End Sub']
instaleaza({'RitmLogica': os.path.join(VBA, 'RitmLogica.bas')}, {'TestRitm': '\n'.join(cod)})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestRitm.Main', 150)
curata(['RitmLogica', 'TestRitm'])

rau = []
def verifica(nume, ok, detalii=''):
    print(('OK    ' if ok else 'ESUAT ') + nume + ('' if ok else ' -> ' + str(detalii)[:300]))
    if not ok:
        rau.append(nume)

rez = {}
if os.path.exists(OUT):
    for l in open(OUT, encoding='latin-1').read().splitlines():
        k, _, v = l.partition('\t')
        rez[k] = v
else:
    print('NU A RULAT', r.stdout[-1500:], r.stderr[-1500:])
for nume, _, ast in CAZURI:
    got = rez.get(nume, 'nu a rulat')
    if nume.startswith(('ProcentOcupat', 'PRAG_', 'RezumatRitm', 'TextServer')):
        got = re.sub(r'(\d),(\d)', r'\1.\2', got)        # separatorul zecimal depinde de limba
    verifica(nume, got == ast, got)

# ------------------------------------------------------------------ statice
def citeste(nume):
    return open(os.path.join(VBA, nume), encoding='utf-8').read()

ritm, tast, nav, flux = citeste('SapRitm.bas'), citeste('Tastatura.bas'), citeste('SapNavigare.bas'), citeste('Flux.bas')
verifica('SapRitm nu trimite taste si nu muta ferestre',
         not re.search(r'keybd_event|SendInput|PostMessage|SetForegroundWindow|ApasaTaste|TasteazaText', ritm))
verifica('Tastatura: tastele locale asteapta SAP (PentruTasta, InainteDeTasta, DupaTasta) si textul tastat la fel',
         'SapRitm.PentruTasta(hAsteptat, e)' in tast and 'SapRitm.InainteDeTasta hAsteptat' in tast
         and 'SapRitm.DupaTasta hAsteptat, e' in tast and 'SapRitm.DupaTasta hAsteptat, "text"' in tast)
_cu_pauza = re.search(r'Else\s+(?:\'[^\n]*\n\s+If SapServer\.PentruTasta[^\n]*\n\s+)?ApasaCombinatie e\s+Sleep pauza', tast)
verifica('Tastatura: celelalte taste (ENTER, F-uri) pastreaza PauzaTasteMs', bool(_cu_pauza))
verifica('SapNavigare: asezarea tine cont de procesorul SAP si de tastele locale (fara mouse pe SAP)',
         'SapRitm.Ocupat(h)' in nav and 'Tastatura.UltimeleTasteLocale()' in nav and 'SAP liber, procesor' in nav
         and 'Public Function InchideListaIstoric' in nav)
verifica('Flux: VERIFICA, reluarea blocului o data si ritmul la fiecare tichet',
         'Case "VERIFICA"' in flux and 'ReiaBlocDupaVerificare v, r, sarite, total, k, pas' in flux
         and 'SapRitm.StartRulare' in flux and 'SapRitm.SetPrudent True' in flux and 'ScrieRitm pas' in flux
         and 'InStr(mReluate, cheie) = 0' in flux)
_set = citeste('Setari.bas')
verifica('Config: RitmSap, LinisteTastaMs, AsteptareTastaMaxMs in catalog',
         all(re.search(r'K l, S_TIMPI, "%s", "%s"' % (k, v), _set) for k, v in
             (('RitmSap', 'DA'), ('LinisteTastaMs', '30'), ('AsteptareTastaMaxMs', '3000'))))
verifica('Config: LinisteEcranLocalMs 100 in catalog (v4.00)', bool(re.search(r'K l, S_TIMPI, "LinisteEcranLocalMs", "100"', _set)))
_az = nav[nav.index('Private Sub AsteaptaAsezare'):]
_az = _az[:_az.index('End Sub')]
verifica('SapNavigare: dupa taste locale asezarea cere LinisteEcranLocalMs, doar cu procesorul masurat (v4.00)',
         'faraMouse = cuProcesor And Tastatura.UltimeleTasteLocale()' in _az
         and 'If faraMouse Then linisteMs = RitmLogica.LinisteEcranLocal(linisteMs' in _az
         and _az.index('If faraMouse Then linisteMs') < re.search(r'^\s*Do\s*$', _az, re.M).start())
_sh = [open(os.path.join(AICI, f), encoding='utf-8').read() for f in ('build_all.sh', 'build_fara_licenta.sh')]
verifica('RitmLogica si SapRitm in ambele liste de build', all(',RitmLogica,SapRitm' in t for t in _sh))
verifica('Energie si Notificari in ambele liste de build (v4.01)', all(re.search(r',Energie[, ]', t) and re.search(r',Notificari[, ]', t) for t in _sh))
# v4.01: energia (ceas 1 ms, fara economie, fara sleep) pe toata rularea / lista, si inapoi la sfarsit
_rf = flux[flux.index('Public Sub RuleazaFlux'):flux.index('Private Sub AsteaptaUrmatorulPas')]
_en = citeste('Energie.bas')
verifica('Energie: timeBeginPeriod/timeEndPeriod, SetThreadExecutionState si ProcessPowerThrottling, fara taste si ferestre',
         'timeBeginPeriod(CEAS_MS)' in _en and 'timeEndPeriod CEAS_MS' in _en
         and 'SetThreadExecutionState(ES_CONTINUOUS Or ES_SYSTEM_REQUIRED Or ES_DISPLAY_REQUIRED)' in _en
         and 'SetThreadExecutionState ES_CONTINUOUS' in _en and 'PROCESS_POWER_THROTTLING As Long = 4' in _en
         and not re.search(r'keybd_event|SendInput|SetForegroundWindow|MsgBox|ApasaTaste', _en))
verifica('Flux: Energie.StartRulare dupa mRuleaza = True; StopRulare in FinalRulare, OprireRulare si Renunta',
         _rf.index('mRuleaza = True') < _rf.index('Energie.StartRulare') < _rf.index('Licenta.EsteBlocat')
         and 'FinalRulare:\n    mRuleaza = False\n    Energie.StopRulare' in _rf
         and _rf.count('Energie.StopRulare') == 2
         and 'Energie.StopRulare' in flux[flux.index('Private Sub Renunta'):flux.index('Private Function DeRulat')])
verifica('Flux: SAP adus in fata = scos din economie (ambele locuri)', flux.count('Energie.PentruSap SapNavigare.ActiveazaSap()') == 2)
verifica('Flux: pauza dintre tichete din Config (PauzaIntreTicheteSec), nu 5 s fixe',
         'AsteaptaIntreTichete PauzaIntreTichete(),' in _rf and 'AsteaptaIntreTichete 5' not in flux
         and bool(re.search(r'K l, S_TICHETE, "PauzaIntreTicheteSec", "1", "NUM"', _set)))
_no = citeste('Notificari.bas')
_sen = citeste('Sentry.bas')
_pz = _sen[_sen.index('Private Sub Pauza('):]
_pz = _pz[:_pz.index('End Sub')]
_opr = _rf[_rf.index('OprireRulare:'):]
_fin = _rf[_rf.index('FinalRulare:'):_rf.index('TrateazaEroareTichetLista:')]
verifica('Notificari: FlashWindowEx + mail Outlook, fara dialog in Anunta (doar in Proba)',
         'FlashWindowEx fi' in _no and 'FLASHW_TIMERNOFG' in _no and 'm.Send' in _no
         and 'MsgBox' not in _no[_no.index('Public Sub Anunta'):_no.index('Public Sub Proba')]
         and 'MsgBox' not in _no[_no.index('Private Function TrimiteMail'):])
verifica('Notificari: lista terminata (inainte de raport), lista oprita nu de tine (inainte de fereastra), Sentry pe pauza; nu la fiecare tichet Sentry',
         'Notificari.Anunta' in _pz
         and 'If raportLista And Not mSentry Then' in _fin and _fin.index('Notificari.Anunta') < _fin.index('AfiseazaRaportLista totalLista')
         and _opr.index('Notificari.Anunta') < _opr.index('raspuns = MsgBox(mesajOprire')
         and 'If raportLista And Not mSentry And Not EsteOprireUtilizator(nrErr, descr) Then' in _opr[:_opr.index('Notificari.Anunta')])
# v4.03: contoarele I/O ale SAP Logon: doar citire, folosite doar cu DA, niciodata la pasii care creeaza documente
_srv = citeste('SapServer.bas')
verifica('SapServer: doar GetProcessIoCounters cu PROCESS_QUERY_LIMITED_INFORMATION, fara taste si ferestre',
         'GetProcessIoCounters' in _srv and 'PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000' in _srv
         and not re.search(r'keybd_event|SendInput|SetForegroundWindow|MsgBox|ApasaTaste|PostMessage|SendMessage', _srv)
         and 'RaspunsGata = ' in _srv and 'If mMod <> RitmLogica.SERVER_DA Or Not mMarcat Then Exit Function' in _srv)
_ap = tast[tast.index('Public Sub ApasaTaste'):tast.index('Public Function UltimeleTasteLocale')]
verifica('Tastatura: contoarele de plecare chiar inainte de tasta catre server (ramura fara ritm)',
         'If SapServer.PentruTasta(hAsteptat, e) Then SapServer.InainteDeTasta hAsteptat, e\n                    ApasaCombinatie e\n                    Sleep pauza' in _ap)
_as = nav[nav.index('Private Sub AsteaptaAsezare'):nav.index('Public Function DescriereAsezare')]
verifica('SapNavigare.AsteaptaAsezare: serverul doar dupa taste catre server, cu procesorul masurat, dupa iesirea pasilor care creeaza',
         _as.index('If fixa Or linisteMs <= 0') < _as.index('SapServer.RaspunsGata')
         and 'If cuProcesor And Not faraMouse And sc = CURSOR_NECUNOSCUT Then serverGata = SapServer.RaspunsGata(linisteMs)' in _as
         and 'And Not faraMouse And Not serverGata Then' in _as and '"SAP liber, server (I/O)"' in _as)
_sch = nav[nav.index('Public Function AsteaptaSchimbare'):nav.index('Private Sub AsteaptaAsezare')]
verifica('SapNavigare.AsteaptaSchimbare: raspunsul serverului doar scurteaza linistea la plafon, dupa schimbare',
         'If sc = CURSOR_NECUNOSCUT And schimbat And linisteNecesara > plafonCuCursorMs And SapRitm.CuProcesor() Then' in _sch
         and 'If SapServer.RaspunsGata(plafonCuCursorMs) Then linisteNecesara = plafonCuCursorMs' in _sch
         and 'descriere = CuServer(descriere)' in _sch)
verifica('Flux: SapServer pornit cu ritmul, oprit cu energia; Config ServerContoare MASOARA',
         'SapRitm.StartRulare                  \' v3.98: ritmul dupa SAP de la zero (fara modul prudent)\n    SapServer.StartRulare' in flux
         and flux.count('SapServer.StopRulare') == 3
         and bool(re.search(r'K l, S_TIMPI, "ServerContoare", "MASOARA", "LISTA:MASOARA,DA,NU"', _set))
         and all(re.search(r',SapServer[, ]', t) for t in _sh))
verifica('Config: EnergieRulare DA, NotificareMail DA, NotificareMailCatre gol; meniul Unelte are Mail de proba',
         bool(re.search(r'K l, S_TIMPI, "EnergieRulare", "DA", "DANU"', _set))
         and bool(re.search(r'K l, S_TICHETE, "NotificareMail", "DA", "DANU"', _set))
         and bool(re.search(r'K l, S_TICHETE, "NotificareMailCatre", "", "TEXT"', _set))
         and '|Notificari.Proba"' in citeste('Interfata.bas'))
_tmpl = open(os.path.join(AICI, 'EditorPasi.tmpl'), encoding='utf-8').read()
verifica('EditorPasi: VERIFICA in ACTIUNI, validat si in legenda',
         ',VERIFICA"' in _tmpl and 'Case "VERIFICA"' in _tmpl and 'VERIFICA (citeste campul' in _tmpl)

_fx = flux[flux.index('Private Sub VerificaSchimbareMinima'):flux.index('Private Function PrimulRandBlocRulare')]
verifica('v4.12: Flux verifica MIN dupa ASTEAPTA_SCHIMBARE; sub MIN cu FARA_SCB: SCB gri marcat, reluare o data; altfel oprire',
         'If minPx > 0 Then VerificaSchimbareMinima h, stare, minPx, blocFaraScb, pas' in flux
         and 'RitmLogica.OptiuniAsteptare(valoare, liniste, rezerva, popupAsteptat, minPx, blocFaraScb)' in flux
         and _fx.index('If Len(blocFaraScb) > 0 And Not Sabloane.ScbGriPt() Then') < _fx.index('Sabloane.MarcheazaScbGriPt')
         < _fx.index('mReluareFaraScb = True') < _fx.index('Err.Raise ERR_CONFIG'))
_rb = flux[flux.index('Private Sub ReiaBlocDupaVerificare'):flux.index('Private Sub IesiDinTranzactie')]
verifica('v4.12: reluarea fara SCB porneste de la primul rand al blocului din toata rularea, fara ritm prudent',
         'prim = PrimulRandBlocRulare(v, bloc)' in _rb and 'If Not faraScb Then SapRitm.SetPrudent True' in _rb
         and _rb.index('IesiDinTranzactie mReluareH, pas') < _rb.index('r = prim - 1'))
verifica('v4.12: SapNavigare.UltimaSchimbarePx: -1 la inceput, masurat la liniste si rezerva',
         'mUltimaSchimbarePx = -1' in _sch and _sch.count('mUltimaSchimbarePx = PixeliNumar(') == 2)
_sab = citeste('Sabloane.bas')
_mo = _sab[_sab.index('Public Function MotivFaraScbPtCurent'):_sab.index('Public Sub MarcheazaScbGriPt')]
verifica('v4.12: Sabloane: SCB gri -> motivul fara SCB (blocul SCB se sare, Fara SCB deschide Conditions); uitat la recunoastere',
         _mo.index('If mScbGriPt Then') < _mo.index('SablonLogica.MotivFaraScbPt(')
         and 'mScbGriPt = False' in _sab[_sab.index('Private Sub Reseteaza'):])
verifica('v4.12: EditorPasi valideaza ASTEAPTA_SCHIMBARE prin RitmLogica.OptiuniAsteptare',
         'RitmLogica.OptiuniAsteptare(valoare, liniste, rezerva, popup, minPx, blocFaraScb)' in _tmpl)

print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
