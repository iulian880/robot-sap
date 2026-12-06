"""Cutia neagra (v4.02) in LibreOffice Basic: regulile pure din CutieLogica (cate capturi, inelul, numele fisierelor,
cutiile vechi de sters), plus verificari statice: CutieNeagra doar citeste ecranul si scrie pe disc doar la oprire,
Flux o porneste la fiecare tichet, o umple dupa fiecare pas si o salveaza la oprire, modulele sunt in build.
    python3 tools/test_cutie_neagra.py
"""
import os, re, sys, tempfile
from test_interpretor_util import ruleaza, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(AICI, '..', 'vba')
OUT = os.path.join(tempfile.gettempdir(), 'robot_sap_test_cutie.txt')

CAZURI = [  # (nume, expresie Basic, asteptat)
    # Config CutieNeagra
    ('NrCapturiCutie 10', 'CStr(CutieLogica.NrCapturiCutie("10"))', '10'),
    ('NrCapturiCutie gol -> 10', 'CStr(CutieLogica.NrCapturiCutie(""))', '10'),
    ('NrCapturiCutie text -> 10', 'CStr(CutieLogica.NrCapturiCutie("da"))', '10'),
    ('NrCapturiCutie 0 = oprita', 'CStr(CutieLogica.NrCapturiCutie(" 0 "))', '0'),
    ('NrCapturiCutie negativ -> 0', 'CStr(CutieLogica.NrCapturiCutie("-5"))', '0'),
    ('NrCapturiCutie peste 30 -> 30', 'CStr(CutieLogica.NrCapturiCutie("500"))', '30'),
    ('CUTIE_IMPLICIT 10', 'CStr(CutieLogica.CUTIE_IMPLICIT)', '10'),
    ('CUTII_PASTRATE 30', 'CStr(CutieLogica.CUTII_PASTRATE)', '30'),
    # memoria: 16 biti pe pixel, cel mult 96 MB
    ('CapacitateCutie 1920x1080: toate 10', 'CStr(CutieLogica.CapacitateCutie(10, 1920, 1080))', '10'),
    ('CapacitateCutie doua ecrane 3840x1080: 10', 'CStr(CutieLogica.CapacitateCutie(10, 3840, 1080))', '10'),
    ('CapacitateCutie 4K 3840x2160: 6', 'CStr(CutieLogica.CapacitateCutie(10, 3840, 2160))', '6'),
    ('CapacitateCutie 30 pe 2560x1440: 13', 'CStr(CutieLogica.CapacitateCutie(30, 2560, 1440))', '13'),
    ('CapacitateCutie ecran urias: cel putin 1', 'CStr(CutieLogica.CapacitateCutie(10, 20000, 20000))', '1'),
    ('CapacitateCutie ecran necunoscut: cerut', 'CStr(CutieLogica.CapacitateCutie(7, 0, 0))', '7'),
    ('CapacitateCutie oprita: 0', 'CStr(CutieLogica.CapacitateCutie(0, 1920, 1080))', '0'),
    # inelul
    ('CapturiPastrate 3 din 10', 'CStr(CutieLogica.CapturiPastrate(3, 10))', '3'),
    ('CapturiPastrate 25 din 10', 'CStr(CutieLogica.CapturiPastrate(25, 10))', '10'),
    ('CapturiPastrate 0', 'CStr(CutieLogica.CapturiPastrate(0, 10))', '0'),
    ('SlotCutie inainte de plin: in ordine', 'CStr(CutieLogica.SlotCutie(3, 10, 2))', '2'),
    ('SlotCutie fix plin: cea mai veche in 0', 'CStr(CutieLogica.SlotCutie(10, 10, 0))', '0'),
    ('SlotCutie dupa 25: cea mai veche e a 16-a (loc 5)', 'CStr(CutieLogica.SlotCutie(25, 10, 0))', '5'),
    ('SlotCutie dupa 25: cea mai noua (loc 4)', 'CStr(CutieLogica.SlotCutie(25, 10, 9))', '4'),
    ('SlotCutie fara capacitate: 0', 'CStr(CutieLogica.SlotCutie(5, 0, 1))', '0'),
    # numele fisierelor
    ('NumeCapturaCutie pas', 'CutieLogica.NumeCapturaCutie(3, "pas16 TASTE CTRL+TAB*2 TAB = ok")', '03_pas16_TASTE_CTRL+TAB_2_TAB_=_ok'),
    ('NumeCapturaCutie caractere interzise', 'CutieLogica.NumeCapturaCutie(12, "OPRIT la Pas 5: ""a\\b"" <x>?")', '12_OPRIT_la_Pas_5_a_b_x'),
    ('NumeCapturaCutie gol', 'CutieLogica.NumeCapturaCutie(1, "")', '01'),
    ('NumeCapturaCutie lung: 60 de caractere', 'CStr(Len(CutieLogica.NumeCapturaCutie(1, String(100, "a"))))', '63'),
    ('FaraInterzise tichet', 'CutieLogica.FaraInterzise("AFC0012345")', 'AFC0012345'),
    ('FaraInterzise TAB si spatii', 'CutieLogica.FaraInterzise("a" & Chr(9) & " b")', 'a_b'),
    # cutiile vechi
    ('CutiiDeSters sub limita: nimic', 'CutieLogica.CutiiDeSters("2026-12-01_100000" & Chr(10) & "2026-12-02_100000", 30)', ''),
    ('CutiiDeSters cele mai vechi, cu dubluri (zip + dosar)',
     'CutieLogica.CutiiDeSters("2026-12-03_090000_AFC2" & Chr(10) & "2026-12-01_080000" & Chr(10) & "2026-12-03_090000_AFC2" & '
     'Chr(10) & "2026-12-02_120000_AFC1" & Chr(10) & "", 2)', '2026-12-01_080000'),
    ('CutiiDeSters pastrate 1', 'Replace(CutieLogica.CutiiDeSters("c" & Chr(10) & "a" & Chr(10) & "b", 1), Chr(10), ",")', 'a,b'),
    ('CutiiDeSters gol', 'CutieLogica.CutiiDeSters("", 30)', ''),
]

cod = ['Option Explicit', '',
       'Sub Main()', '    Dim f As Integer', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT),
       '    On Error Resume Next']
for nume, expr, _ in CAZURI:
    cod += ['    Err.Clear', '    Print #f, %s & Chr(9) & %s' % (vb(nume), expr),
            '    If Err.Number <> 0 Then Print #f, %s & Chr(9) & "EROARE " & Err.Description' % vb(nume)]
cod += ['    Close #f', 'End Sub']
instaleaza({'CutieLogica': os.path.join(VBA, 'CutieLogica.bas')}, {'TestCutie': '\n'.join(cod)})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestCutie.Main', 150)
curata(['CutieLogica', 'TestCutie'])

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
    verifica(nume, got == ast, got)

# ------------------------------------------------------------------ statice
def citeste(nume):
    return open(os.path.join(VBA, nume), encoding='utf-8').read()

cn, cap, flux, setari = citeste('CutieNeagra.bas'), citeste('Capturi.bas'), citeste('Flux.bas'), citeste('Setari.bas')
_cap = cn[cn.index('Public Sub Captura'):cn.index('Public Function Salveaza')]
verifica('CutieNeagra.Captura: doar copie in memorie (fara fisiere, taste, ferestre), Excel in fata = nimic',
         'Capturi.CopiazaZona' in _cap and '"XLMAIN"' in _cap
         and not re.search(r'SalveazaBitmapJpeg|Open |Kill|MkDir|keybd_event|SendInput|SetForegroundWindow|ApasaTaste|MsgBox|Jurnal\.Scrie', _cap))
verifica('CutieNeagra: fara taste si fara ferestre aduse in fata; un singur MsgBox (meniul ArataUltima)',
         not re.search(r'keybd_event|SendInput|SetForegroundWindow|ApasaTaste|ActiveazaSap', cn)
         and cn.count('MsgBox') == 1 and cn.index('MsgBox') > cn.index('Public Sub ArataUltima'))
_cz = cap[cap.index('Public Function CopiazaZona'):cap.index('Public Function SalveazaBitmapJpeg')]
verifica('Capturi.CopiazaZona: DIB de 16 biti refolosit, BitBlt fara CAPTUREBLT, DC-urile eliberate',
         'CreateDIBSection' in _cz and 'BITI_CUTIE' in _cz and 'BITI_CUTIE As Integer = 16' in cap
         and 'SRCCOPY Or CAPTUREBLT' not in _cz and 'DeleteDC dcMem' in _cz and 'ReleaseDC 0, dcEcran' in _cz
         and 'latBmp <> latime Or inaltBmp <> inaltime' in _cz)
verifica('CutieNeagra.Salveaza: JPEG + cutie.txt + log.txt + pasi.txt, zip, Log, cele vechi sterse; o data pe tichet',
         all(x in cn for x in ('Capturi.SalveazaBitmapJpeg', '"\\cutie.txt"', '"\\log.txt"', '"\\pasi.txt"',
                                'Capturi.Arhiveaza(dosar, False)', 'StergeVechi baza', 'If Len(mSalvata) > 0 Then')))
verifica('CutieNeagra.Elibereaza: DeleteObject pe fiecare bitmap', 'If mBmp(i) <> 0 Then DeleteObject mBmp(i)' in cn)
_rf = flux[flux.index('Public Sub RuleazaFlux'):flux.index('Private Sub AsteaptaUrmatorulPas')]
_opr = _rf[_rf.index('OprireRulare:'):]
_trat = _rf[_rf.index('TrateazaEroareTichetLista:'):_rf.index('Eroare:')]
verifica('Flux: Start la fiecare tichet (dupa Energie.StartRulare), Captura dupa fiecare pas cand nu e rulare cu poze',
         _rf.index('Energie.StartRulare') < _rf.index('CutieNeagra.Start') < _rf.index('Licenta.EsteBlocat')
         and 'CutieNeagra.Captura EtichetaCutie(' in _rf
         and _rf.index('PozaPas IIf(Len(mRezPas) > 0, mRezPas, "ok"), True') < _rf.index('CutieNeagra.Captura EtichetaCutie('))
verifica('Flux: la oprire ecranul (nu intre tichete), salvarea dupa diagnostic si nu dupa un tichet terminat, apoi Elibereaza',
         'ElseIf Not intreTichete Then\n        CutieNeagra.Captura' in _opr
         and _opr.index('ScrieDiagnosticOprire') < _opr.index('CutieNeagra.Salveaza') < _opr.index('CutieNeagra.Elibereaza')
         and 'If Not dupaInchidere And Not mCuPoze Then cutie = CutieNeagra.Salveaza(' in _opr
         and _opr.index('CutieNeagra.Salveaza') < _opr.index('mesajOprire = IIf(intreTichete')
         and _opr.index('If Len(cutie) > 0 Then') < _opr.index('Notificari.Anunta'))
verifica('Flux: tichet cu problema intr-o lista: ecranul inainte de Easy Access si cutia salvata',
         _trat.index('CutieNeagra.Captura "PROBLEMA') < _trat.index('CutieNeagra.Salveaza(') < _trat.index('AsiguraEasyAccessDacaSapDeschis(mSapActivat, documentCreat) Then\n        On Error Resume Next'))
verifica('Flux: Elibereaza si la sfarsit normal si la renuntare',
         'CutieNeagra.Elibereaza' in _rf[_rf.index('FinalRulare:'):_rf.index('mModLista = False', _rf.index('FinalRulare:'))]
         and 'CutieNeagra.Elibereaza' in flux[flux.index('Private Sub Renunta'):flux.index('Private Function DeRulat')])
verifica('Flux: FoaiePasiCutie fara erori (chemata in handler-ul de oprire)',
         bool(re.search(r'Private Function FoaiePasiCutie\(\) As String\n    On Error Resume Next', flux)))
verifica('Config: CutieNeagra 10 (S_ALTELE); meniul Unelte are Cutia neagra (ultima)',
         bool(re.search(r'K l, S_ALTELE, "CutieNeagra", "10", "NUM"', setari))
         and '|CutieNeagra.ArataUltima"' in citeste('Interfata.bas'))
_sh = [open(os.path.join(AICI, f), encoding='utf-8').read() for f in ('build_all.sh', 'build_fara_licenta.sh')]
verifica('CutieLogica si CutieNeagra in ambele liste de build', all(re.search(r',CutieLogica,CutieNeagra[, ]', t) for t in _sh))
verifica('verifica.sh compileaza CutieNeagra si ruleaza testul', all(x in open(os.path.join(AICI, 'verifica.sh'), encoding='utf-8').read()
                                                                for x in ('CutieNeagra.Elibereaza', 'test_cutie_neagra')))

if rau:
    print('ESUATE: %d' % len(rau))
    sys.exit(1)
print('TOATE TESTELE AU TRECUT')
