"""Testul pentru BrowserLogica.bas (tichetele ServiceNow prin EdgeDriver): JSON, base64, facturile pe randuri,
versiunea Edge fata de driver, textele JavaScript si corpul inchiderii. Ruleaza modulul in LibreOffice Basic.
    python3 tools/test_browser_logica.py
"""
import os, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_browser_logica_')
OUT = os.path.join(SCR, 'out.txt')

# v3.80: SENTRY MODE (doar citire): link-urile listelor, filtrul din link, categoriile si rezumatul. Date anonimizate.
import base64 as _b64, json as _json
_Q_SENTRY = 'company_code=' + '1' * 32 + '^business_service=' + '2' * 32 + '^stateIN1,10,18^ORstateIN1,10,18'
_STARE = _json.dumps({'4' * 32: {'list_controller': {'_': {'groupBy': '', 'query': _Q_SENTRY, 'currentPage': 0}}}},
                     separators=(',', ':'))
_B64 = _b64.b64encode(_STARE.encode()).decode()
_LINK1 = 'https://snow.example/now/cwf/agent/list/params/list-id/' + '3' * 32
_LINK2 = _LINK1.replace('3' * 32, '5' * 32) + '/__state__/b64~' + _B64
_LINK2URL = _LINK2.replace(_B64, _B64.replace('+', '-').replace('/', '_').rstrip('='))
_R = {  # randuri ScriptTicheteSentry: numar|sys_id|state|alocare|rezolvare|opened_at|sys_updated_on
    'A': 'AFC0000003|' + 'c' * 32 + '|10|EU||2026-11-20 08:00:00|2026-11-20 09:00:00',
    'B': 'AFC0000001|' + 'a' * 32 + '|1|||2026-11-18 08:00:00|2026-11-18 08:00:00',
    'C': 'AFC0000002|' + 'b' * 32 + '|10|ALTUL||2026-11-19 08:00:00|x',
    'D': 'AFC0000004|' + 'd' * 32 + '|18|EU||2026-11-17 08:00:00|x',
    'E': 'AFC0000005|' + 'e' * 32 + '|10|EU|2026-11-10 10:00:00|2026-11-16 08:00:00|x',
    'F': 'AFC0000006|' + 'f' * 32 + '|1|||2026-11-21 08:00:00|x',
}
_IN = '\t'.join([_R['A'], _R['B'], _R['C'], 'stricat', _R['D'], _R['E'], _R['A']])
_CLAS = '~'.join(['NEALOCAT|AFC0000001|' + 'a' * 32 + '|1|2026-11-18 08:00:00|2026-11-18 08:00:00',
                  'DE_PROCESAT|AFC0000003|' + 'c' * 32 + '|10|2026-11-20 08:00:00|2026-11-20 09:00:00',
                  'ALTUL|AFC0000002|' + 'b' * 32 + '|10|2026-11-19 08:00:00|x',
                  'IGNORAT|AFC0000004|' + 'd' * 32 + '|18|2026-11-17 08:00:00|x',
                  'REDESCHIS|AFC0000005|' + 'e' * 32 + '|10|2026-11-16 08:00:00|x'])


def _vbt(s):   # text Python cu TAB-uri -> expresie Basic
    return ' & Chr(9) & '.join(vb(x) for x in s.split('\t'))


_CL = 'BrowserLogica.ClasificaSentry(%s)' % _vbt(_IN)
_CL2 = 'BrowserLogica.ClasificaSentry(%s)' % _vbt('\t'.join([_R['A'], _R['B'], _R['F'], _R['C']]))
CAZURI_SENTRY = [
    ('LinkuriSentry: rand nou, spatii, ; si dubluri; doar http(s)',
     'Replace(BrowserLogica.LinkuriSentry(%s & Chr(13) & Chr(10) & " x ; " & %s & "  " & %s), Chr(10), "~")'
     % (vb(_LINK1), vb(_LINK2), vb(_LINK1)), _LINK1 + '~' + _LINK2),
    ('LinkuriSentry gol', 'BrowserLogica.LinkuriSentry("  ")', ''),
    ('ListIdDinLink', 'BrowserLogica.ListIdDinLink(%s)' % vb(_LINK1), '3' * 32),
    ('ListIdDinLink cu __state__ dupa id', 'BrowserLogica.ListIdDinLink(%s)' % vb(_LINK2), '5' * 32),
    ('ListIdDinLink litere mari -> mici', 'BrowserLogica.ListIdDinLink(%s)' % vb(_LINK1.replace('3' * 32, 'A' * 32)), 'a' * 32),
    ('ListIdDinLink id prea lung -> gol', 'BrowserLogica.ListIdDinLink(%s)' % vb(_LINK1 + '3'), ''),
    ('ListIdDinLink fara list-id -> gol', 'BrowserLogica.ListIdDinLink("https://snow.example/now/cwf/agent/home")', ''),
    ('FiltruDinLink din __state__ (query)', 'BrowserLogica.FiltruDinLink(%s)' % vb(_LINK2), _Q_SENTRY),
    ('FiltruDinLink base64url fara =', 'BrowserLogica.FiltruDinLink(%s)' % vb(_LINK2URL), _Q_SENTRY),
    ('FiltruDinLink fara __state__ -> gol', 'BrowserLogica.FiltruDinLink(%s)' % vb(_LINK1), ''),
    ('FiltruDinLink base64 stricat -> gol', 'BrowserLogica.FiltruDinLink(%s)' % vb(_LINK1 + '/__state__/b64~@@@@'), ''),
    ('FiltruDinLink JSON fara query -> gol',
     'BrowserLogica.FiltruDinLink(%s)' % vb(_LINK1 + '/__state__/b64~' + _b64.b64encode(b'{"a":1}').decode()), ''),
    ('FiltruSigur cu TAB -> gol', 'BrowserLogica.FiltruSigur("state=10" & Chr(9) & "x")', ''),
    ('FiltruSigur spatii la capete', 'BrowserLogica.FiltruSigur("  state=10 ")', 'state=10'),
    ('ScriptTicheteSentry fara filtru -> gol', 'BrowserLogica.ScriptTicheteSentry("x_demo_case", " ")', ''),
    ('ScriptTicheteSentry tabel nesigur -> gol', 'BrowserLogica.ScriptTicheteSentry("x;alert(1)", "state=10")', ''),
    ('ScriptDefinitieLista id nevalid -> gol', 'BrowserLogica.ScriptDefinitieLista("abc")', ''),
    ('CategorieSentry al meu Open', 'BrowserLogica.CategorieSentry("10", "EU", "")', 'DE_PROCESAT'),
    ('CategorieSentry New nealocat', 'BrowserLogica.CategorieSentry("1", "", "")', 'NEALOCAT'),
    ('CategorieSentry Open nealocat', 'BrowserLogica.CategorieSentry("10", "", "")', 'NEALOCAT'),
    ('CategorieSentry New al meu', 'BrowserLogica.CategorieSentry("1", "EU", "")', 'NOU_AL_TAU'),
    ('CategorieSentry al unui coleg', 'BrowserLogica.CategorieSentry("10", "ALTUL", "")', 'ALTUL'),
    ('CategorieSentry redeschis (resolved_at)', 'BrowserLogica.CategorieSentry("10", "EU", "2026-11-19 11:50:57")', 'REDESCHIS'),
    ('CategorieSentry Awaiting Info', 'BrowserLogica.CategorieSentry("18", "EU", "")', 'IGNORAT'),
    ('CategorieSentry Resolved', 'BrowserLogica.CategorieSentry("6", "EU", "2026-11-19 11:50:57")', 'IGNORAT'),
    ('CategorieSentry Awaiting Info nealocat', 'BrowserLogica.CategorieSentry("18", "", "")', 'IGNORAT'),
    ('ClasificaSentry: coada intai (cel mai vechi primul), fara dubluri si randuri stricate',
     'Replace(%s, Chr(10), "~")' % _CL, _CLAS),
    ('ClasificaSentry gol', 'BrowserLogica.ClasificaSentry("")', ''),
    ('RezumatSentry', 'BrowserLogica.RezumatSentry(%s)' % _CL,
     '5 tichete: 1 de procesat (AFC0000003), 1 nealocat (AFC0000001), 1 redeschis (AFC0000005), 1 al unui coleg, 1 in alta stare'),
    ('RezumatSentry gol', 'BrowserLogica.RezumatSentry("")', '0 tichete'),
    ('NoiSentry prima cautare: coada si redeschisele',
     'Replace(BrowserLogica.NoiSentry(%s, ""), Chr(10), "~")' % _CL,
     '~'.join(x for x in _CLAS.split('~') if not x.startswith(('ALTUL', 'IGNORAT')))),
    ('NoiSentry aceeasi lista -> nimic', 'BrowserLogica.NoiSentry(%s, %s)' % (_CL, _CL), ''),
    ('NoiSentry un tichet nou -> doar el', 'BrowserLogica.NoiSentry(%s, %s)' % (_CL2, _CL),
     'NEALOCAT|AFC0000006|' + 'f' * 32 + '|1|2026-11-21 08:00:00|x'),
    # v3.81: procesarea. Tichetele alocate altcuiva nu se ating si nu cer Assign to me.
    ('CategorieCereAssign NEALOCAT', 'CStr(BrowserLogica.CategorieCereAssign("NEALOCAT"))', 'True'),
    ('CategorieCereAssign DE_PROCESAT', 'CStr(BrowserLogica.CategorieCereAssign("DE_PROCESAT"))', 'False'),
    ('CategorieCereAssign ALTUL', 'CStr(BrowserLogica.CategorieCereAssign("ALTUL"))', 'False'),
    ('CategorieInCoada ALTUL', 'CStr(BrowserLogica.CategorieInCoada("ALTUL"))', 'False'),
    ('PrimulDinCoadaSentry: cel mai vechi din coada', 'BrowserLogica.PrimulDinCoadaSentry(%s, "")' % _CL,
     'NEALOCAT|AFC0000001|' + 'a' * 32 + '|1|2026-11-18 08:00:00|2026-11-18 08:00:00'),
    ('PrimulDinCoadaSentry: sare tichetele incercate', 'BrowserLogica.PrimulDinCoadaSentry(%s, "AFC0000001=")' % _CL,
     'DE_PROCESAT|AFC0000003|' + 'c' * 32 + '|10|2026-11-20 08:00:00|2026-11-20 09:00:00'),
    ('PrimulDinCoadaSentry: toate incercate -> gol',
     'BrowserLogica.PrimulDinCoadaSentry(%s, "afc0000001=x" & Chr(10) & "AFC0000003=")' % _CL, ''),
    ('PrimulDinCoadaSentry gol', 'BrowserLogica.PrimulDinCoadaSentry("", "")', ''),
    ('AdaugaSaritSentry', 'Replace(BrowserLogica.AdaugaSaritSentry("AFC0000001=x", "afc0000003"), Chr(10), "~")',
     'AFC0000001=x~AFC0000003='),
    ('AdaugaSaritSentry fara dubluri', 'BrowserLogica.AdaugaSaritSentry("AFC0000001=x", "AFC0000001")', 'AFC0000001=x'),
    ('EsteSaritSentry da', 'CStr(BrowserLogica.EsteSaritSentry("AFC0000001=x" & Chr(10) & "AFC0000003=", "AFC0000003"))', 'True'),
    ('EsteSaritSentry nu (prefix)', 'CStr(BrowserLogica.EsteSaritSentry("AFC00000011=x", "AFC0000001"))', 'False'),
    ('SariteDupaCautare: updated gol se completeaza', 'BrowserLogica.SariteDupaCautare("AFC0000003=", %s)' % _CL,
     'AFC0000003=2026-11-20 09:00:00'),
    ('SariteDupaCautare: neschimbat ramane', 'BrowserLogica.SariteDupaCautare("AFC0000003=2026-11-20 09:00:00", %s)' % _CL,
     'AFC0000003=2026-11-20 09:00:00'),
    ('SariteDupaCautare: schimbat -> iese (se reia)',
     'BrowserLogica.SariteDupaCautare("AFC0000003=2026-11-19 07:00:00" & Chr(10) & "AFC0000009=y", %s)' % _CL, 'AFC0000009=y'),
    ('SariteDupaCautare gol', 'BrowserLogica.SariteDupaCautare("", %s)' % _CL, ''),
    ('NumereScoaseSentry', 'BrowserLogica.NumereScoaseSentry("AFC0000003=a" & Chr(10) & "AFC0000009=y", "AFC0000009=y")',
     'AFC0000003'),
    ('NumereScoaseSentry nimic', 'BrowserLogica.NumereScoaseSentry("AFC0000009=y", "AFC0000009=y")', ''),
    ('InactivSecunde simplu', 'CStr(BrowserLogica.InactivSecunde(185000, 5000))', '180'),
    ('InactivSecunde ticks negative (peste 24,8 zile)', 'CStr(BrowserLogica.InactivSecunde(-1000, -121000))', '120'),
    ('InactivSecunde trecere prin 0 (49,7 zile)', 'CStr(BrowserLogica.InactivSecunde(3000, -2000))', '5'),
    ('ScriptAssignToMe numar nevalid -> gol', 'BrowserLogica.ScriptAssignToMe("AFC1; x")', ''),
    # v3.81: comutatorul listelor (Config SentryListeOprite)
    ('ListaSentryActiva nimic oprit', 'CStr(BrowserLogica.ListaSentryActiva("", 2))', 'True'),
    ('ListaSentryActiva lista oprita', 'CStr(BrowserLogica.ListaSentryActiva("1, 2", 2))', 'False'),
    ('ListaSentryActiva 12 nu e 2', 'CStr(BrowserLogica.ListaSentryActiva("12", 2))', 'True'),
    ('ComutaListaSentry opreste', 'BrowserLogica.ComutaListaSentry("", 2)', '2'),
    ('ComutaListaSentry opreste a doua, ordonat', 'BrowserLogica.ComutaListaSentry("3", 1)', '1, 3'),
    ('ComutaListaSentry porneste', 'BrowserLogica.ComutaListaSentry("1, 2, 3", 2)', '1, 3'),
    ('ComutaListaSentry porneste ultima -> gol', 'BrowserLogica.ComutaListaSentry("2", 2)', ''),
    ('ComutaListaSentry text murdar', 'BrowserLogica.ComutaListaSentry(" 2;x 1 ,1 ", 3)', '1, 2, 3'),
]
CONTINE_SENTRY = [
    ('TextAnuntSentry nealocat', 'Replace(BrowserLogica.TextAnuntSentry("AFC0000001", "NEALOCAT", 15, 10), Chr(13) & Chr(10), "/")',
     ['AFC0000001', '(nealocat)', 'in 15 s', 'Assign to me', 'nu folosi mouse-ul', 'Nu = aman 10 minute', 'Niciun clic = incep']),
]


# v4.04: SENTRY pregateste din timp cel mult 4 tichete din coada (doar citire). Randuri "numar|sys_updated_on|stare|
# atasament|text". Date anonimizate.
def _vbl(s):   # text Python cu ~ intre randuri -> expresie Basic cu Chr(10)
    return ' & Chr(10) & '.join(vb(x) for x in s.split('~'))


_L1 = 'NEALOCAT|AFC0000001|' + 'a' * 32 + '|1|2026-11-18 08:00:00|2026-11-18 08:00:00'
_L3 = 'DE_PROCESAT|AFC0000003|' + 'c' * 32 + '|10|2026-11-20 08:00:00|2026-11-20 09:00:00'
_L6 = 'NEALOCAT|AFC0000006|' + 'f' * 32 + '|1|2026-11-21 08:00:00|x'
_P1 = 'AFC0000001|2026-11-18 08:00:00|GATA||PT -> PT'
_P3 = 'AFC0000003|2026-11-20 09:00:00|GATA||x'
CAZURI_PREG = [
    ('NrPregatiteSentry gol -> 4', 'CStr(BrowserLogica.NrPregatiteSentry(""))', '4'),
    ('NrPregatiteSentry 2', 'CStr(BrowserLogica.NrPregatiteSentry(" 2 "))', '2'),
    ('NrPregatiteSentry peste 4 -> 4 (cererea utilizatorului)', 'CStr(BrowserLogica.NrPregatiteSentry("9"))', '4'),
    ('NrPregatiteSentry 0 = deloc', 'CStr(BrowserLogica.NrPregatiteSentry("0"))', '0'),
    ('NrPregatiteSentry negativ -> 0', 'CStr(BrowserLogica.NrPregatiteSentry("-1"))', '0'),
    ('NrPregatiteSentry text -> 4', 'CStr(BrowserLogica.NrPregatiteSentry("abc"))', '4'),
    ('NrPregatiteSentry zecimal', 'CStr(BrowserLogica.NrPregatiteSentry("2,5"))', '2'),
    ('DePregatitSentry: primul din coada', 'BrowserLogica.DePregatitSentry(%s, "", "", 4)' % _CL2, _L1),
    ('DePregatitSentry: urmatorul nepregatit',
     'BrowserLogica.DePregatitSentry(%s, "", %s, 4)' % (_CL2, vb(_P1)), _L3),
    ('DePregatitSentry: al treilea', 'BrowserLogica.DePregatitSentry(%s, "", %s, 4)' % (_CL2, _vbl(_P3 + '~' + _P1)), _L6),
    ('DePregatitSentry: toti pregatiti -> gol (colegii nu)',
     'BrowserLogica.DePregatitSentry(%s, "", %s, 4)' % (_CL2, _vbl(_P3 + '~' + _P1 + '~AFC0000006|x|OCR||')), ''),
    ('DePregatitSentry: schimbat in ServiceNow -> din nou',
     'BrowserLogica.DePregatitSentry(%s, "", "AFC0000001|2026-11-17 08:00:00|GATA||", 4)' % _CL2, _L1),
    ('DePregatitSentry: cel mult 1 si e pregatit -> gol', 'BrowserLogica.DePregatitSentry(%s, "", %s, 1)' % (_CL2, vb(_P1)), ''),
    ('DePregatitSentry: cel mult 2, al treilea nu', 'BrowserLogica.DePregatitSentry(%s, "", %s, 2)' % (_CL2, _vbl(_P1 + '~' + _P3)), ''),
    ('DePregatitSentry: incercatele nu se numara', 'BrowserLogica.DePregatitSentry(%s, "AFC0000001=", "", 1)' % _CL2, _L3),
    ('DePregatitSentry: 0 = deloc', 'BrowserLogica.DePregatitSentry(%s, "", "", 0)' % _CL2, ''),
    ('DePregatitSentry gol', 'BrowserLogica.DePregatitSentry("", "", "", 4)', ''),
    ('PunePregatireSentry: | si randuri curatate',
     'BrowserLogica.PunePregatireSentry("", "afc0000001", "u1", "GATA", "ATT", "a|b" & Chr(10) & "c")', 'AFC0000001|u1|GATA|ATT|a/b c'),
    ('PunePregatireSentry: inlocuieste, la sfarsit',
     'Replace(BrowserLogica.PunePregatireSentry(%s, "AFC0000001", "u1", "GATA", "ATT", "ok"), Chr(10), "~")'
     % _vbl('AFC0000001|u1|OCR|ATT|~AFC0000003|u3|GATA||'), 'AFC0000003|u3|GATA||~AFC0000001|u1|GATA|ATT|ok'),
    ('PunePregatireSentry: textul cel mult 300', 'CStr(Len(BrowserLogica.PunePregatireSentry("", "A", "u", "GATA", "", String(400, "x"))))',
     '310'),
    ('PunePregatireSentry fara numar -> neschimbat', 'BrowserLogica.PunePregatireSentry("X|u|GATA||", " ", "u", "GATA", "", "")',
     'X|u|GATA||'),
    ('PregatireSentry', 'BrowserLogica.PregatireSentry(%s, "afc0000003")' % _vbl(_P1 + '~' + _P3), '2026-11-20 09:00:00|GATA||x'),
    ('PregatireSentry nepregatit -> gol', 'BrowserLogica.PregatireSentry(%s, "AFC0000006")' % vb(_P1), ''),
    ('CuratePregatiteSentry: doar cele din liste, neschimbate',
     'BrowserLogica.CuratePregatiteSentry(%s, %s)' % (_vbl(_P1 + '~AFC0000003|vechi|GATA||~AFC0000009|x|GATA||'), _CL), _P1),
    ('CuratePregatiteSentry fara liste -> gol', 'BrowserLogica.CuratePregatiteSentry(%s, "")' % vb(_P1), ''),
    ('ScoasePregatiteSentry', 'Replace(BrowserLogica.ScoasePregatiteSentry(%s, %s), Chr(10), "~")'
     % (_vbl(_P1 + '~AFC0000003|vechi|GATA||~AFC0000009|x|GATA||'), vb(_P1)), 'AFC0000003~AFC0000009'),
    ('ScoasePregatiteSentry nimic', 'BrowserLogica.ScoasePregatiteSentry(%s, %s)' % (vb(_P1), vb(_P1)), ''),
    ('PregatiteCuStarea OCR', 'Replace(BrowserLogica.PregatiteCuStarea(%s, "OCR"), Chr(10), "~")'
     % _vbl('A|u|OCR||~B|u|GATA||~C|u|OCR||'), 'A~C'),
    ('RezumatPregatiteSentry', 'BrowserLogica.RezumatPregatiteSentry(%s)'
     % _vbl('A|u|GATA||~B|u|PROBLEMA||x~C|u|OCR||~D|u|PROBLEMA||y~E|u|EROARE||z'),
     'pregatite din timp: 1 gata, 2 cu problema (B, D), 1 OCR in lucru, 1 necitite'),
    ('RezumatPregatiteSentry gol', 'BrowserLogica.RezumatPregatiteSentry("")', ''),
    ('ProblemaPregatireSentry: problema cu acelasi updated',
     'BrowserLogica.ProblemaPregatireSentry("AFC0000001|2026-11-18 08:00:00|PROBLEMA||redeschis", %s)' % vb(_L1), 'redeschis'),
    ('ProblemaPregatireSentry: schimbat de atunci -> gol',
     'BrowserLogica.ProblemaPregatireSentry("AFC0000001|2026-11-17 08:00:00|PROBLEMA||redeschis", %s)' % vb(_L1), ''),
    ('ProblemaPregatireSentry: gata -> gol', 'BrowserLogica.ProblemaPregatireSentry(%s, %s)' % (vb(_P1), vb(_L1)), ''),
    ('ProblemaPregatireSentry: fara text',
     'BrowserLogica.ProblemaPregatireSentry("AFC0000001|2026-11-18 08:00:00|PROBLEMA||", %s)' % vb(_L1),
     'problema la pregatirea din timp'),
    ('DetaliiPregatiteSentry', 'Replace(BrowserLogica.DetaliiPregatiteSentry(%s), Chr(10), "~")' % _vbl(_P1 + '~B|u|EROARE||'),
     'AFC0000001: gata - PT -> PT~B: necitit (il face robotul ca de obicei)'),
    ('EtichetaPregatireSentry OCR', 'BrowserLogica.EtichetaPregatireSentry("OCR")', 'PDF scanat, OCR in fundal'),
]

# fiecare caz: (nume, expresie Basic care da un text, rezultatul asteptat)
Q = 'Chr(34)'
CAZURI = [
    ('JsonText cu ghilimele, \\ si rand nou',
     'BrowserLogica.JsonText("a" & Chr(34) & "b\\c" & Chr(10) & "d")', '"a\\"b\\\\c\\nd"'),
    ('JsonText caracter de control', 'BrowserLogica.JsonText("x" & Chr(1))', '"x\\u0001"'),
    ('JsonValoare sessionId', 'BrowserLogica.JsonValoare("{" & Q & "value" & Q & ":{" & Q & "sessionId" & Q & ":" & Q & "ab12" & Q & "}}", "sessionId")', 'ab12'),
    ('JsonValoare lipsa', 'BrowserLogica.JsonValoare("{}", "x")', ''),
    ('JsonValoare cu \\n si \\"', 'Replace(BrowserLogica.JsonValoare("{" & Q & "value" & Q & ":" & Q & "l1\\nl2 \\" & Q & "q\\" & Q & Q & "}", "value"), Chr(10), "/")', 'l1/l2 "q"'),
    ('JsonValoare cu \\u0041', 'BrowserLogica.JsonValoare("{" & Q & "v" & Q & ":" & Q & "\\u0041b" & Q & "}", "v")', 'Ab'),
    ('Base64Decodeaza UEsDBA==', 'OcteteHex(BrowserLogica.Base64Decodeaza("UEsDBA=="))', '50 4B 03 04'),
    ('Base64Decodeaza fara padding', 'OcteteHex(BrowserLogica.Base64Decodeaza("TWFu"))', '4D 61 6E'),
    ('Base64Decodeaza un singur =', 'OcteteHex(BrowserLogica.Base64Decodeaza("TWE="))', '4D 61'),
    ('FacturiPeRanduri',
     'Replace(BrowserLogica.FacturiPeRanduri("300529457" & Chr(13) & Chr(10) & " 300529458 " & Chr(13) & Chr(10) & Chr(13) & Chr(10)), Chr(10), "/")',
     '300529457/300529458'),
    ('FacturiPeRanduri una', 'BrowserLogica.FacturiPeRanduri("300529457")', '300529457'),
    ('VersiuniPotrivite egale', 'CStr(BrowserLogica.VersiuniPotrivite("Edg/156.0.4314.58", "MSEdgeDriver 156.0.4314.58 (abc)"))', 'True'),
    ('VersiuniPotrivite diferite', 'CStr(BrowserLogica.VersiuniPotrivite("Edg/156.0.4314.60", "MSEdgeDriver 156.0.4314.58 (abc)"))', 'False'),
    ('VersiuniPotrivite gol', 'CStr(BrowserLogica.VersiuniPotrivite("", "MSEdgeDriver 156.0.4314.58"))', 'False'),
    # v3.84: msedgedriver porneste ascuns; calea intre ghilimele (si cu spatii), portul din Config
    ('ComandaDriver', 'BrowserLogica.ComandaDriver(" C:\\Web Driver\\msedgedriver.exe ", 9515)',
     '"C:\\Web Driver\\msedgedriver.exe" --port=9515'),
    ('VersiuneMajora', 'BrowserLogica.VersiuneMajora("Edg/156.0.4314.58")', '156.0.4314.58'),
    ('CorpInchidere pas 1',
     'BrowserLogica.CorpInchidere("300529457" & Chr(13) & Chr(10) & "300529458", 1)',
     '{"invoice_numbers":"300529457\\n300529458","comments":"300529457\\n300529458"}'),
    ('CorpInchidere pas 2',
     'BrowserLogica.CorpInchidere("300529457", 2)',
     '{"close_notes":"300529457","resolution_code":"solved","state":"6"}'),
    ('CampNumere factura', 'BrowserLogica.CampNumere("Invoice Creation (Internal)", "invoice_numbers,u_credit_note_numbers")', 'invoice_numbers'),
    ('CampNumere credit note', 'BrowserLogica.CampNumere("Credit Note Creation", "invoice_numbers,u_credit_note_numbers")', 'u_credit_note_numbers'),
    ('CampNumere credit note: preferat campul cu number', 'BrowserLogica.CampNumere("Credit Note Creation", "u_credit_note_reason,u_credit_note_numbers")', 'u_credit_note_numbers'),
    ('CampNumere credit note, litere mari', 'BrowserLogica.CampNumere("CREDIT NOTE", "invoice_numbers,u_credit_note_numbers")', 'u_credit_note_numbers'),
    ('CampNumere credit note fara camp -> gol', 'BrowserLogica.CampNumere("Credit Note Creation", "invoice_numbers")', ''),
    ('CampNumere fara lista -> invoice_numbers', 'BrowserLogica.CampNumere("Invoice Creation", "")', 'invoice_numbers'),
    ('CorpInchidere pas 1 credit note',
     'BrowserLogica.CorpInchidere("1", 1, "u_credit_note_numbers")', '{"u_credit_note_numbers":"1","comments":"1"}'),
    ('CorpInchidere camp nesigur -> camp implicit',
     'BrowserLogica.CorpInchidere("1", 1, "x" & Chr(34) & ":1," & Chr(34) & "state")', '{"invoice_numbers":"1","comments":"1"}'),
    ('JsonLista doua ferestre', 'Join(BrowserLogica.JsonLista("{" & Q & "value" & Q & ":[" & Q & "CDwindow-A1" & Q & ", " & Q & "CDwindow-B2" & Q & "]}", "value"), "/")', 'CDwindow-A1/CDwindow-B2'),
    ('JsonLista goala', 'CStr(UBound(BrowserLogica.JsonLista("{" & Q & "value" & Q & ":[]}", "value")))', '-1'),
    ('JsonLista lipsa', 'CStr(UBound(BrowserLogica.JsonLista("{}", "value")))', '-1'),
    ('AdresaBaza din link de lista', 'BrowserLogica.AdresaBaza("https://snow.example.com/now/cwf/agent/list/params/list-id/abc")', 'https://snow.example.com'),
    ('AdresaBaza doar server cu /', 'BrowserLogica.AdresaBaza("https://snow.example.com/")', 'https://snow.example.com'),
    ('PaginaTichete link de lista', 'BrowserLogica.PaginaTichete("https://snow.example.com/now/cwf/agent/list/params/list-id/abc")', 'https://snow.example.com/now/cwf/agent/list/params/list-id/abc'),
    ('PaginaTichete doar server', 'BrowserLogica.PaginaTichete("https://snow.example.com")', 'https://snow.example.com/now/cwf/agent/home'),
    ('IncepeInBrowser WEB', 'CStr(BrowserLogica.IncepeInBrowser("WEB", "TASTE"))', 'True'),
    ('IncepeInBrowser TICHET_DESCHIDE', 'CStr(BrowserLogica.IncepeInBrowser("-", "tichet_deschide"))', 'True'),
    ('IncepeInBrowser pas SAP', 'CStr(BrowserLogica.IncepeInBrowser("SAP", "TASTE"))', 'False'),
    ('IncepeInBrowser ASTEAPTA_FISIER', 'CStr(BrowserLogica.IncepeInBrowser("-", "ASTEAPTA_FISIER"))', 'False'),
    ('EsteSysId bun', 'CStr(BrowserLogica.EsteSysId("0123456789abcdef0123456789abcdef"))', 'True'),
    ('EsteSysId scurt', 'CStr(BrowserLogica.EsteSysId("889fea"))', 'False'),
    ('EsteSysId cu caractere straine', 'CStr(BrowserLogica.EsteSysId("889fea263ba0935837ca3f24c3e45ab\'"))', 'False'),
    ('MesajEroareTichet 401', 'BrowserLogica.MesajEroareTichet("EROARE" & Chr(9) & "401" & Chr(9) & "Unauthorized")',
     'Sesiunea ServiceNow a expirat sau nu ai drept: deschide Edge-ul robotului si verifica logarea (HTTP 401 Unauthorized).'),
    ('MesajEroareTichet 500', 'BrowserLogica.MesajEroareTichet("EROARE" & Chr(9) & "500" & Chr(9) & "Server Error")',
     'ServiceNow a raspuns cu o eroare (HTTP 500 Server Error).'),
    ('MesajEroareTichet fara retea', 'BrowserLogica.MesajEroareTichet("EROARE" & Chr(9) & "0" & Chr(9) & "TypeError: Failed to fetch")',
     'Pagina nu a putut vorbi cu ServiceNow: TypeError: Failed to fetch.'),
    ('JsonValoare mare (150000 caractere)', 'CStr(Len(BrowserLogica.JsonValoare("{" & Q & "value" & Q & ":" & Q & "OK" & Chr(9) & "a.xlsx" & Chr(9) & Mare(150000) & Q & "}", "value")))', '150010'),
    ('JsonValoare sub 2 s pe 200000 de caractere, Base64 liniar', 'CStr(Repede())', 'True'),
    ('Base64Decodeaza mare (200000 caractere)', 'CStr(UBound(BrowserLogica.Base64Decodeaza(Mare(200000))) + 1)', '150000'),
    ('EsteNumarTichet AFC0002854', 'CStr(BrowserLogica.EsteNumarTichet("AFC0002854"))', 'True'),
    ('EsteNumarTichet cu apostrof', 'CStr(BrowserLogica.EsteNumarTichet("AFC01\'+1"))', 'False'),
    ('EsteNumarTichet fara cifre', 'CStr(BrowserLogica.EsteNumarTichet("AFC"))', 'False'),
    ('ScriptProposeSolution refuza numar nesigur', 'CStr(Len(BrowserLogica.ScriptProposeSolution("1", "A\'B")))', '0'),
    ('ScriptTichetDupaNumar refuza numar nesigur', 'CStr(Len(BrowserLogica.ScriptTichetDupaNumar("x_demo_case", "A\'B")))', '0'),
    ('NumarTichetCurat spatii si litere mici', 'BrowserLogica.NumarTichetCurat(" afc0000190 ")', 'AFC0000190'),
    ('NumarTichetCurat invalid', 'CStr(Len(BrowserLogica.NumarTichetCurat("AFC 01")))', '0'),
    ('NumarTichetCurat gol', 'CStr(Len(BrowserLogica.NumarTichetCurat("")))', '0'),
    ('StareTichetInchisa 6', 'CStr(BrowserLogica.StareTichetInchisa("6"))', 'True'),
    ('StareTichetInchisa 3', 'CStr(BrowserLogica.StareTichetInchisa("3"))', 'True'),
    ('StareTichetInchisa 7', 'CStr(BrowserLogica.StareTichetInchisa("7"))', 'True'),
    ('StareTichetInchisa 1', 'CStr(BrowserLogica.StareTichetInchisa("1"))', 'False'),
    ('StareTichetInchisa 10', 'CStr(BrowserLogica.StareTichetInchisa("10"))', 'False'),
    ('StareTichetInchisa 18', 'CStr(BrowserLogica.StareTichetInchisa("18"))', 'False'),
    ('StareTichetInchisa gol', 'CStr(BrowserLogica.StareTichetInchisa(""))', 'False'),
    ('ScriptListaAtasamente refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptListaAtasamente("x_demo_case", "abc\'")))', '0'),
    ('ScriptTichetDupaNumarComplet refuza numar nesigur', 'CStr(Len(BrowserLogica.ScriptTichetDupaNumarComplet("x_demo_case", "A\'B")))', '0'),
    ('ScriptAtaseazaFisier refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "abc\'", "a.pdf", "JVBERg==")))', '0'),
    ('ScriptAtaseazaFisier refuza nume cu apostrof', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "a\'b.pdf", "JVBERg==")))', '0'),
    ('ScriptAtaseazaFisier refuza nume cu cale', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "..\\a.pdf", "JVBERg==")))', '0'),
    ('ScriptAtaseazaFisier refuza nume gol', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "", "JVBERg==")))', '0'),
    ('ScriptAtaseazaFisier refuza base64 cu alte caractere', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "a.pdf", "JVB\'ERg==")))', '0'),
    ('ScriptAtaseazaFisier refuza continut gol', 'CStr(Len(BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "a.pdf", "")))', '0'),
    ('ScriptAwaitingInfo refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptAwaitingInfo("x_demo_case", "abc\'", "x")))', '0'),
    ('ListaTicheteCurata mai multe si fara dubluri',
     'BrowserLogica.ListaTicheteCurata(" afc0002854, AFC0002855; afc0002856 " & Chr(10) & "AFC0002854")',
     'AFC0002854, AFC0002855, AFC0002856'),
    ('ListaTicheteCurata cu token nevalid -> gol',
     'BrowserLogica.ListaTicheteCurata("AFC0002854, AFC12")', ''),
    ('NumarTicheteInLista 3', 'CStr(BrowserLogica.NumarTicheteInLista("AFC0002854 AFC0002855 AFC0002856"))', '3'),
    ('PrimulTichetDinLista', 'BrowserLogica.PrimulTichetDinLista("AFC0002854, AFC0002855")', 'AFC0002854'),
    ('RestTicheteDinLista', 'BrowserLogica.RestTicheteDinLista("AFC0002854, AFC0002855, AFC0002856", "AFC0002854")',
     'AFC0002855, AFC0002856'),
    ('EtichetaTicheteAlese 1', 'BrowserLogica.EtichetaTicheteAlese("AFC0002854")', 'AFC0002854'),
    ('EtichetaTicheteAlese 3', 'BrowserLogica.EtichetaTicheteAlese("AFC0002854, AFC0002855, AFC0002856")', 'AFC0002854 (+2)'),
    # v3.77: tichetele care nu sunt Open se proceseaza doar cu confirmare; Continua lista dupa o oprire
    ('StareTichetOpen 10', 'CStr(BrowserLogica.StareTichetOpen(" 10 "))', 'True'),
    ('StareTichetOpen 18 (Awaiting Info)', 'CStr(BrowserLogica.StareTichetOpen("18"))', 'False'),
    ('StareTichetOpen 1 (New)', 'CStr(BrowserLogica.StareTichetOpen("1"))', 'False'),
    ('StareTichetOpen gol', 'CStr(BrowserLogica.StareTichetOpen(""))', 'False'),
    ('TicheteDupa 1', 'BrowserLogica.TicheteDupa("AFC0000001, AFC0000002, AFC0000003", 1)', 'AFC0000002, AFC0000003'),
    ('TicheteDupa 2', 'BrowserLogica.TicheteDupa("AFC0000001 AFC0000002 AFC0000003", 2)', 'AFC0000003'),
    ('TicheteDupa toate procesate', 'BrowserLogica.TicheteDupa("AFC0000001, AFC0000002", 2)', ''),
    ('TicheteDupa peste capat', 'BrowserLogica.TicheteDupa("AFC0000001, AFC0000002", 5)', ''),
    ('TicheteDupa 0', 'BrowserLogica.TicheteDupa("AFC0000001, AFC0000002", 0)', 'AFC0000001, AFC0000002'),
    ('TicheteDupa lista goala', 'BrowserLogica.TicheteDupa("", 0)', ''),
    ('MotivScurtTichet curat',
     'BrowserLogica.MotivScurtTichet("Lipseste atasamentul." & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "Alege alt tichet. (dupa 2 s de rulare)")',
     'Lipseste atasamentul.'),
    # v3.78: tichetul rezolvat si redeschis (resolved_at ramane completat), aprobarea ServiceNow
    ('TichetRedeschis Open cu resolved_at', 'CStr(BrowserLogica.TichetRedeschis("10", "2026-11-19 11:50:57"))', 'True'),
    ('TichetRedeschis Open fara resolved_at', 'CStr(BrowserLogica.TichetRedeschis("10", ""))', 'False'),
    ('TichetRedeschis Open, doar separatori', 'CStr(BrowserLogica.TichetRedeschis("10", " | "))', 'False'),
    ('TichetRedeschis Awaiting Info cu resolved_at', 'CStr(BrowserLogica.TichetRedeschis("18", "2026-11-19 11:50:57"))', 'True'),
    ('TichetRedeschis Resolved (inca rezolvat) nu e redeschis', 'CStr(BrowserLogica.TichetRedeschis("6", "2026-11-19 11:50:57"))', 'False'),
    ('TichetRedeschis Closed nu e redeschis', 'CStr(BrowserLogica.TichetRedeschis("3", "2026-11-19 11:50:57"))', 'False'),
    ('MESAJ_REDESCHIS exact', 'BrowserLogica.MESAJ_REDESCHIS', 'Reopened ticket by requester, check manually. Ticket skipped'),
    ('StareAprobare approved', 'BrowserLogica.StareAprobare("approved", True, "approved", "10")', 'APROBAT'),
    ('StareAprobare approved, randuri necitite', 'BrowserLogica.StareAprobare("approved", False, "", "18")', 'APROBAT'),
    ('StareAprobare requested', 'BrowserLogica.StareAprobare("requested", True, "requested", "18")', 'IN_ASTEPTARE'),
    ('StareAprobare rejected', 'BrowserLogica.StareAprobare("rejected", True, "rejected", "10")', 'RESPINS'),
    ('StareAprobare not requested, fara randuri, Open', 'BrowserLogica.StareAprobare("not requested", True, "", "10")', 'NETRIMIS'),
    ('StareAprobare not_requested (underscore), Open', 'BrowserLogica.StareAprobare("not_requested", True, "", "10")', 'NETRIMIS'),
    ('StareAprobare not requested, randuri refuzate (ACL), Open', 'BrowserLogica.StareAprobare("not requested", False, "", "10")', 'NETRIMIS'),
    ('StareAprobare gol, randuri refuzate -> necunoscut', 'BrowserLogica.StareAprobare("", False, "", "10")', 'NECUNOSCUT'),
    ('StareAprobare gol, fara randuri citite, Open', 'BrowserLogica.StareAprobare("", True, "", "10")', 'NETRIMIS'),
    ('StareAprobare not requested, Awaiting Info fara randuri -> necunoscut',
     'BrowserLogica.StareAprobare("not requested", True, "", "18")', 'NECUNOSCUT'),
    ('StareAprobare not requested cu rand requested -> in asteptare',
     'BrowserLogica.StareAprobare("not requested", True, "requested", "18")', 'IN_ASTEPTARE'),
    ('StareAprobare gol cu randuri fara approved -> in asteptare', 'BrowserLogica.StareAprobare("", True, "not_yet_requested, requested", "10")', 'IN_ASTEPTARE'),
    ('StareAprobare gol cu rand rejected -> respins', 'BrowserLogica.StareAprobare("", True, "requested,rejected", "18")', 'RESPINS'),
    ('StareAprobare not requested cu rand approved -> necunoscut', 'BrowserLogica.StareAprobare("not requested", True, "approved", "10")', 'NECUNOSCUT'),
    ('StareAprobare valoare ciudata -> necunoscut', 'BrowserLogica.StareAprobare("cancelled", True, "", "10")', 'NECUNOSCUT'),
    ('StareAprobare litere mari', 'BrowserLogica.StareAprobare(" Approved ", True, "", "10")', 'APROBAT'),
    ('InternalUserPotrivit egal', 'CStr(BrowserLogica.InternalUserPotrivit("Utilizator  Intern", "utilizator intern"))', 'True'),
    ('InternalUserPotrivit altul', 'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Internist", "Utilizator Intern"))', 'False'),
    ('InternalUserPotrivit Config gol', 'CStr(BrowserLogica.InternalUserPotrivit("", ""))', 'False'),
    # v3.83: AprobareInternalUser = lista de nume despartite prin ";" (nume anonimizate)
    ('InternalUserPotrivit lista, primul nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Unu", "Utilizator Unu; Utilizator Doi"))', 'True'),
    ('InternalUserPotrivit lista, al doilea nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Doi", "Utilizator Unu; Utilizator Doi"))', 'True'),
    ('InternalUserPotrivit lista, alt nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Trei", "Utilizator Unu; Utilizator Doi"))', 'False'),
    ('InternalUserPotrivit lista, doar o parte din nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator", "Utilizator Unu; Utilizator Doi"))', 'False'),
    ('InternalUserPotrivit lista, toata lista ca nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Unu; Utilizator Doi", "Utilizator Unu; Utilizator Doi"))', 'False'),
    ('InternalUserPotrivit lista, spatii in plus si litere mari',
     'CStr(BrowserLogica.InternalUserPotrivit("  UTILIZATOR   doi ", " utilizator unu ;utilizator  Doi;"))', 'True'),
    ('InternalUserPotrivit lista, NBSP si TAB ca spatiu',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator" & Chr(160) & "Doi", "Utilizator Unu;Utilizator" & Chr(9) & "Doi"))', 'True'),
    ('InternalUserPotrivit lista cu intrare goala (a;;b)',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Doi", "Utilizator Unu;;Utilizator Doi"))', 'True'),
    ('InternalUserPotrivit lista doar cu intrari goale',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Unu", " ; ;"))', 'False'),
    ('InternalUserPotrivit Internal User gol, lista cu intrari goale',
     'CStr(BrowserLogica.InternalUserPotrivit("", "Utilizator Unu;;Utilizator Doi"))', 'False'),
    ('InternalUserPotrivit un singur nume, ca inainte',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Unu", "Utilizator Unu"))', 'True'),
    ('UnesteListaNume: lista veche cu un nume + lista noua',
     'BrowserLogica.UnesteListaNume("Utilizator Unu", "Utilizator Unu; Utilizator Doi")', 'Utilizator Unu; Utilizator Doi'),
    ('UnesteListaNume: lista veche goala = lista noua',
     'BrowserLogica.UnesteListaNume("", "Utilizator Unu; Utilizator Doi")', 'Utilizator Unu; Utilizator Doi'),
    ('UnesteListaNume: lista noua goala = lista veche',
     'BrowserLogica.UnesteListaNume("Utilizator Unu", "")', 'Utilizator Unu'),
    ('UnesteListaNume: ordinea veche, apoi numele noi; dublurile (litere, spatii) o data',
     'BrowserLogica.UnesteListaNume(" utilizator  UNU ;Utilizator Trei", "Utilizator Unu; Utilizator Doi")',
     'utilizator UNU; Utilizator Trei; Utilizator Doi'),
    ('UnesteListaNume: intrarile goale (a;;b) se sar',
     'BrowserLogica.UnesteListaNume("Utilizator Unu;;Utilizator Doi", " ; ")', 'Utilizator Unu; Utilizator Doi'),
    ('UnesteListaNume: NBSP = spatiu',
     'BrowserLogica.UnesteListaNume("Utilizator" & Chr(160) & "Unu", "Utilizator Unu")', 'Utilizator Unu'),
    ('UnesteListaNume: ambele goale', 'BrowserLogica.UnesteListaNume("", "")', ''),
    ('UnesteListaNume: dublura in aceeasi lista', 'BrowserLogica.UnesteListaNume("A; a; B", "b")', 'A; B'),
    ('UnesteListaNume: rezultatul se potriveste cu al doilea nume',
     'CStr(BrowserLogica.InternalUserPotrivit("Utilizator Doi", BrowserLogica.UnesteListaNume("Utilizator Unu", "Utilizator Doi")))',
     'True'),
    ('ApproverSigur user ID', 'CStr(BrowserLogica.ApproverSigur("TST1ABC"))', 'True'),
    ('ApproverSigur cu ghilimea', 'CStr(BrowserLogica.ApproverSigur("TST" & Chr(39) & "1"))', 'False'),
    ('ApproverSigur cu spatiu', 'CStr(BrowserLogica.ApproverSigur("TST 1"))', 'False'),
    ('ApproverSigur gol', 'CStr(BrowserLogica.ApproverSigur(""))', 'False'),
    ('TextComentariuAprobare', 'BrowserLogica.TextComentariuAprobare("Raise the request on customer {CLIENT}. Thank you!", " 100001 ")',
     'Raise the request on customer 100001. Thank you!'),
    ('ScriptAprobarePregateste refuza aprobator nesigur', 'CStr(Len(BrowserLogica.ScriptAprobarePregateste("AFC0003822", "x' + "'" + '+alert(1)+' + "'" + '", "c")))', '0'),
    ('ScriptAprobarePregateste refuza numar nesigur', 'CStr(Len(BrowserLogica.ScriptAprobarePregateste("A' + "'" + 'B", "TST1ABC", "c")))', '0'),
    ('TrimiteDupaRaspuns Da', 'CStr(BrowserLogica.TrimiteDupaRaspuns(6))', 'True'),
    ('TrimiteDupaRaspuns niciun clic in 60 s (timeout) = Da', 'CStr(BrowserLogica.TrimiteDupaRaspuns(32000))', 'True'),
    ('TrimiteDupaRaspuns Nu', 'CStr(BrowserLogica.TrimiteDupaRaspuns(7))', 'False'),
    ('TrimiteDupaRaspuns fereastra inchisa / eroare', 'CStr(BrowserLogica.TrimiteDupaRaspuns(0))', 'False'),
    ('SursaRaspunsAprobare Da', 'BrowserLogica.SursaRaspunsAprobare(6)', 'confirmat de tine (Da)'),
    ('SursaRaspunsAprobare timeout', 'BrowserLogica.SursaRaspunsAprobare(32000)', 'fara raspuns in 60 s: trimis automat'),
    ('SursaRaspunsAprobare Nu', 'BrowserLogica.SursaRaspunsAprobare(7)', 'refuzat de tine (Nu)'),
    ('ScriptAprobareStare refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptAprobareStare("x_demo_case", "abc")))', '0'),
    # v3.79: numerele deja completate pe tichet (regula din 30.11.2026) si comentariul nerepetat la reluare (N3)
    ('NumerePeTichet doua campuri', 'BrowserLogica.NumerePeTichet("sales_order_numbers=4500000001 4500000002|invoice_numbers=9000001")',
     'sales_order_numbers: 4500000001 4500000002; invoice_numbers: 9000001'),
    ('NumerePeTichet gol', 'BrowserLogica.NumerePeTichet("")', ''),
    ('NumerePeTichet valoare goala', 'BrowserLogica.NumerePeTichet("invoice_numbers=|credit_note_numbers= ")', ''),
    ('MesajNumerePeTichet', 'BrowserLogica.MesajNumerePeTichet("AFC0000001", "invoice_numbers: 9000001")',
     'Tichetul AFC0000001 are deja numere in ServiceNow (invoice_numbers: 9000001): nu il procesez. Verifica-l de mana '
     '(de ex. redeschis dupa Awaiting Info). Tichet sarit'),
    ('MesajNumerePeTichet are marcajul', 'CStr(InStr(BrowserLogica.MesajNumerePeTichet("AFC1", "x: 1"), BrowserLogica.MARCAJ_NUMERE_PE_TICHET) > 0)', 'True'),
    ('ScriptNumereTichet refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptNumereTichet("x_demo_case", "abc")))', '0'),
    ('ScriptValoareCamp refuza camp nesigur', 'CStr(Len(BrowserLogica.ScriptValoareCamp("x_demo_case", String(32, "a"), "x;alert(1)")))', '0'),
    ('AceleasiFacturi aceeasi lista, alta ordine', 'CStr(BrowserLogica.AceleasiFacturi("300529458" & Chr(10) & "300529457", "300529457" & Chr(13) & Chr(10) & "300529458"))', 'True'),
    ('AceleasiFacturi alt numar', 'CStr(BrowserLogica.AceleasiFacturi("300529457", "300529458"))', 'False'),
    ('AceleasiFacturi camp gol', 'CStr(BrowserLogica.AceleasiFacturi("", "300529457"))', 'False'),
    ('AceleasiFacturi o factura in plus pe tichet', 'CStr(BrowserLogica.AceleasiFacturi("300529457, 300529458", "300529457"))', 'False'),
    ('AceleasiFacturi fara facturi', 'CStr(BrowserLogica.AceleasiFacturi("", ""))', 'False'),
    # v3.79 (N5): intrebarea pentru tichetele care nu sunt Open: doar Da proceseaza; Nu si niciun clic (timeout) = sarit
    ('ProceseazaDupaRaspunsStare Da', 'CStr(BrowserLogica.ProceseazaDupaRaspunsStare(6))', 'True'),
    ('ProceseazaDupaRaspunsStare Nu', 'CStr(BrowserLogica.ProceseazaDupaRaspunsStare(7))', 'False'),
    ('ProceseazaDupaRaspunsStare timeout', 'CStr(BrowserLogica.ProceseazaDupaRaspunsStare(32000))', 'False'),
    # v3.85: Intercompany_EP1, formularele din campurile de atasament (Primary / Secondary / Tertiary)
    ('AtasamenteFormulare ordinea Primary, Secondary, Tertiary; doar Excel, fara dubluri', 'AtFormulare("u_tertiary_attachment=cccccccccccccccccccccccccccccccc=Form C.xlsx|u_primary_attachment=aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa=Form A.xlsx|u_secondary_attachment=bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb=Form B.XLSX|u_other_attachment=aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa=Form A.xlsx|u_quaternary_attachment=dddddddddddddddddddddddddddddddd=approval.pdf|u_bad_attachment=xyz=Form D.xlsx")',
     '3|aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa:Form A.xlsx:u_primary_attachment|bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb:Form B.XLSX:u_secondary_attachment|cccccccccccccccccccccccccccccccc:Form C.xlsx:u_tertiary_attachment'),
    ('AtasamenteFormulare gol', 'AtFormulare("")', '0'),
    ('ScriptDescriereAtasamente refuza sys_id nesigur', 'CStr(Len(BrowserLogica.ScriptDescriereAtasamente("x_demo_case", "abc")))', '0'),
] + CAZURI_SENTRY + CAZURI_PREG
CONTINE = [  # (nume, expresie, fragmente care trebuie sa apara)
    ('IntrebareStareTichet in lista', 'Replace(BrowserLogica.IntrebareStareTichet("AFC0000002", "Awaiting Info", "Titlu test", "AFC0000003"), Chr(13) & Chr(10), "/")',
     ['AFC0000002', 'Awaiting Info', 'nu Open', 'Titlu: Titlu test', 'Confirmi', 'Da = il procesez', 'Nu = il sar',
      'urmatorul tichet din lista (AFC0000003)']),
    ('IntrebareStareTichet ultimul', 'Replace(BrowserLogica.IntrebareStareTichet("AFC0000002", "", "", ""), Chr(13) & Chr(10), "/")',
     ['(necunoscuta)', 'Nu = il sar (nu intru in SAP)']),
    ('IntrebareContinuaLista oprit', 'Replace(BrowserLogica.IntrebareContinuaLista("AFC0000001", "AFC0000002, AFC0000003", True), Chr(13) & Chr(10), "/")',
     ['Sar peste tichetul AFC0000001', 'nerezolvat', 'Log', 'OPRIT', '2 tichete: AFC0000002, AFC0000003', 'SAP Easy Access',
      'Continui?']),
    ('IntrebareContinuaLista terminat', 'Replace(BrowserLogica.IntrebareContinuaLista("AFC0000001", "AFC0000002", False), Chr(13) & Chr(10), "/")',
     ['Tichetul AFC0000001 s-a terminat', '1 tichet: AFC0000002']),
    ('IntrebareContinuaLista fara tichet oprit (v3.79)', 'Replace(BrowserLogica.IntrebareContinuaLista("", "AFC0000002, AFC0000003", True), Chr(13) & Chr(10), "/")',
     ['dupa un tichet terminat', 'nu sar peste niciun tichet', '2 tichete: AFC0000002, AFC0000003']),
    ('IntrebareStareTichet spune de cele 60 s (v3.79)', 'Replace(BrowserLogica.IntrebareStareTichet("AFC0000002", "Awaiting Info", "", ""), Chr(13) & Chr(10), "/")',
     ['Daca nu apesi nimic in 60 s, il sar']),
    ('ScriptPrimulTichet', 'BrowserLogica.ScriptPrimulTichet("x_demo_case")',
     ['X-UserToken', 'g_ck', 'state=10', 'u_primary_attachment', 'x_demo_case', 'assigned_to=javascript:gs.getUserID()',
      'ORDERBYopened_at', 'arguments[arguments.length-1]', 'sysparm_limit=5', 'X-Total-Count', 'opened_at', 'short_description',
      'sysparm_display_value=all']),
    ('InterogarePrimulTichet', 'BrowserLogica.InterogarePrimulTichet()',
     ['active=true', 'assigned_to=javascript:gs.getUserID()', 'state=10', 'ORDERBYopened_at']),
    ('ScriptStareLogare', 'BrowserLogica.ScriptStareLogare("x_demo_case")',
     ['typeof window.g_ck', '/api/now/table/x_demo_case?sysparm_limit=1', 'location.pathname', 'readyState',
      'arguments[arguments.length-1]']),
    ('ScriptDescarcaAtasament', 'BrowserLogica.ScriptDescarcaAtasament("0123456789abcdef0123456789abcdef")',
     ['/api/now/attachment/0123456789abcdef0123456789abcdef/file', 'file_name', 'X-UserToken', 'arguments[arguments.length-1]']),
    ('ScriptActualizeaza', 'BrowserLogica.ScriptActualizeaza("x_demo_case", "abc123", "{" & Q & "state" & Q & ":" & Q & "6" & Q & "}")',
     ['PATCH', '/api/now/table/x_demo_case/abc123', 'X-UserToken', '"state":"6"', 'arguments[arguments.length-1]']),
    ('ScriptProposeSolution', 'BrowserLogica.ScriptProposeSolution("300529457" & Chr(13) & Chr(10) & "300529458", "AFC0003822")',
     ['"AFC0003822"', 'Propose Solution', 'Submit', 'shadowRoot', 'dialog', 'TEXTAREA', '"300529457\\n300529458"', 'arguments[arguments.length-1]',
      'NUGASIT']),
    ('ScriptProposeSolution proba (Cancel, fara Submit)', 'BrowserLogica.ScriptProposeSolution("300529457", "AFC0003822", True)',
     ['var P=true', "'Cancel'", 'proba']),
    ('ScriptProposeSolution implicit nu e proba', 'BrowserLogica.ScriptProposeSolution("300529457", "AFC0003822")', ['var P=false']),
    ('ScriptDescriereAtasamente', 'BrowserLogica.ScriptDescriereAtasamente("x_demo_case", "0123456789abcdef0123456789abcdef")',
     ['/api/now/table/x_demo_case/0123456789abcdef0123456789abcdef?sysparm_display_value=all', '/attachment/i',
      'description', 'X-UserToken', 'arguments[arguments.length-1]']),
    ('ScriptCampuriTichet', 'BrowserLogica.ScriptCampuriTichet("x_demo_case", "0123456789abcdef0123456789abcdef")',
     ['/api/now/table/x_demo_case/0123456789abcdef0123456789abcdef?sysparm_display_value=all', 'service_offering',
      'credit', 'invoice', 'X-UserToken', 'arguments[arguments.length-1]']),
    ('ScriptStareTichet', 'BrowserLogica.ScriptStareTichet("x_demo_case", "0123456789abcdef0123456789abcdef")',
     ['/api/now/table/x_demo_case/0123456789abcdef0123456789abcdef?sysparm_fields=state', 'X-UserToken',
      'arguments[arguments.length-1]']),
    ('ScriptListaAtasamente', 'BrowserLogica.ScriptListaAtasamente("x_demo_case", "0123456789abcdef0123456789abcdef")',
     ['/api/now/attachment?sysparm_query=table_name=x_demo_case^table_sys_id=0123456789abcdef0123456789abcdef',
      'sysparm_fields=sys_id,file_name', 'sysparm_limit=100', 'X-UserToken', 'arguments[arguments.length-1]']),
    ('ScriptTichetDupaNumarComplet', 'BrowserLogica.ScriptTichetDupaNumarComplet("x_demo_case", "AFC0002854")',
     ['/api/now/table/x_demo_case?sysparm_query=number=AFC0002854', 'sysparm_limit=1', 'sysparm_display_value=all',
      'u_primary_attachment', 'assigned_to', 'state', 'X-UserToken', 'NIMIC', 'arguments[arguments.length-1]']),
    ('ScriptAtaseazaFisier', 'BrowserLogica.ScriptAtaseazaFisier("x_demo_case", "0123456789abcdef0123456789abcdef", "1800000001_AFC0000001 (1).pdf", "JVBERg==")',
     ['/api/now/attachment/file?table_name=x_demo_case&table_sys_id=0123456789abcdef0123456789abcdef&file_name=',
      "encodeURIComponent('1800000001_AFC0000001 (1).pdf')", "method:'POST'", "'Content-Type':'application/pdf'", 'X-UserToken',
      "atob('JVBERg==')", 'sys_id', 'arguments[arguments.length-1]']),
    ('ScriptAwaitingInfo', 'BrowserLogica.ScriptAwaitingInfo("x_demo_case", "0123456789abcdef0123456789abcdef", "Amount not approved yet. " & Q & "x" & Q)',
     ['PATCH', '/api/now/table/x_demo_case/0123456789abcdef0123456789abcdef', '"state":"18"',
      '"comments":"Amount not approved yet. \\"x\\""', 'X-UserToken', 'arguments[arguments.length-1]']),
    ('ScriptTichetDupaNumar', 'BrowserLogica.ScriptTichetDupaNumar("x_demo_case", "AFC0002854")',
     ['/api/now/table/x_demo_case?sysparm_query=number=AFC0002854', 'sysparm_limit=1', 'sys_id', 'X-UserToken',
      'NIMIC', 'arguments[arguments.length-1]']),
    # v3.84: driverul ruleaza ascuns, deci nu mai e "fereastra neagra" de inchis: robotul il opreste singur
    ('MesajVersiuniDiferite oprit', 'BrowserLogica.MesajVersiuniDiferite("Edg/158.0.4370.33", "MSEdgeDriver 156.0.4314.58 (abc)", "C:\\WebDriver\\msedgedriver.exe", True)',
     ['Edge are versiunea 158.0.4370.33, iar msedgedriver 156.0.4314.58', 'Descarca msedgedriver 158.0.4370.33 (x64)',
      'pune-l la C:\\WebDriver\\msedgedriver.exe si porneste din nou',
      'Robotul a oprit driverul vechi']),
    ('MesajVersiuniDiferite neoprit', 'BrowserLogica.MesajVersiuniDiferite("Edg/158.0.4370.33", "MSEdgeDriver 156.0.4314.58 (abc)", "C:\\x.exe", False)',
     ['msedgedriver 156.0.4314.58', 'Task Manager (msedgedriver.exe)', 'inainte sa inlocuiesti fisierul']),
] + CONTINE_SENTRY

# viteza (Timer din LibreOffice are rezolutie de o secunda, de aici marjele): JsonValoare pe 200000 de caractere sub 2 s; Base64 liniar (de 4 ori mai mult text -> cel mult ~8 ori mai
# mult timp; concatenarea caracter cu caracter crestea cu patratul, ~16 ori)
linii = ['Function Repede() As Boolean', '    Dim t As Double, tj As Double, tjt As Double, t1 As Double, t4 As Double, j As String, v As String, b As Variant, k As Long',
         '    j = "{" & Chr(34) & "value" & Chr(34) & ":" & Chr(34) & Mare(200000) & Chr(34) & "}"',
         '    t = Timer', '    v = BrowserLogica.JsonValoare(j, "value")', '    tj = Timer - t',
         '    t = Timer', '    For k = 1 To 4', '        b = BrowserLogica.Base64Decodeaza(Mare(50000))', '    Next k', '    t1 = Timer - t',
         '    t = Timer', '    b = BrowserLogica.Base64Decodeaza(v)', '    t4 = Timer - t',
         '    t = Timer', '    j = BrowserLogica.JsonText(Mare(200000) & Chr(34) & "\\" & Chr(10))', '    tjt = Timer - t',
         '    Repede = tj < 2 And Len(v) = 200000 And t4 < 2 * t1 + 2 And tjt < 2 And Len(j) = 200008', 'End Function', '',
         'Function Mare(n As Long) As String', '    Dim s As String', '    s = "AAAA"', '    Do While Len(s) < n', '        s = s & s', '    Loop', '    Mare = Left(s, n)', 'End Function', '',
         'Function AtFormulare(ByVal lista As String) As String', '    Dim ids() As String, nume() As String, cp() As String, n As Long, i As Long, s As String',
         '    n = BrowserLogica.AtasamenteFormulare(lista, ids, nume, cp)', '    s = CStr(n)',
         '    For i = 1 To n', '        s = s & "|" & ids(i) & ":" & nume(i) & ":" & cp(i)', '    Next i', '    AtFormulare = s', 'End Function', '',
         'Function OcteteHex(b) As String', '    Dim i As Long, s As String',
         '    For i = LBound(b) To UBound(b)', '        s = s & IIf(Len(s) > 0, " ", "") & Right("0" & Hex(b(i)), 2)',
         '    Next i', '    OcteteHex = s', 'End Function', '',
         'Sub Main', '    Dim f As Integer, Q As String', '    Q = Chr(34)', '    f = FreeFile',
         '    Open %s For Output As #f' % vb(OUT), '    On Error Resume Next']
for nume, expr, _ in CAZURI:
    linii += ['    Err.Clear', '    Print #f, %s & Chr(9) & %s' % (vb(nume), expr),
              '    If Err.Number <> 0 Then Print #f, %s & Chr(9) & "EROARE " & Err.Description' % vb(nume)]
for nume, expr, _ in CONTINE:
    linii += ['    Err.Clear', '    Print #f, %s & Chr(9) & Replace(%s, Chr(10), " ")' % (vb(nume), expr),
              '    If Err.Number <> 0 Then Print #f, %s & Chr(9) & "EROARE " & Err.Description' % vb(nume)]
linii += ['    Close #f', 'End Sub']

# v3.22 review: fisierul descarcat se scrie cu Put dintr-un Byte() (un Variant ar adauga un antet in fisier)
import re as _re
_t = open(os.path.join(AICI, '..', 'vba', 'Tichete.bas'), encoding='utf-8').read()
_put = _re.findall(r'^\s*Put #\w+, \d+, (\w+)', _t, _re.M)
_ok_put = bool(_put) and all(_re.search(r'Dim[^\n]*\b%s\(\) As Byte' % v, _t) for v in _put)
instaleaza({'BrowserLogica': os.path.join(AICI, '..', 'vba', 'BrowserLogica.bas')},
           {'TestBrowserLogica': '\n'.join(linii) + '\n'})
try:
    import time as _t0m
    _t0 = _t0m.time()
    r = ruleaza('Standard.TestBrowserLogica.Main', 400)
    _durata = _t0m.time() - _t0
finally:
    curata(['BrowserLogica', 'TestBrowserLogica'])

if not os.path.exists(OUT):
    print('NU A RULAT (modulul lipseste sau nu compileaza)', r.stdout[-800:], r.stderr[-800:])
    print('1 TESTE AU ESUAT')
    sys.exit(1)
rez = {}
for l in open(OUT, encoding='utf-8', errors='replace').read().splitlines():
    if '\t' in l:
        k, v = l.split('\t', 1)
        rez.setdefault(k, v)
rau = 0
for nume, _, asteptat in CAZURI:
    got = rez.get(nume)
    ok = got == asteptat
    print(('OK    ' if ok else 'ESUAT ') + '%s%s' % (nume, '' if ok else ' -> %r (asteptat %r)' % (got, asteptat)))
    rau += not ok
for nume, _, fragmente in CONTINE:
    got = rez.get(nume) or ''
    lipsa = [x for x in fragmente if x not in got]
    print(('OK    ' if not lipsa else 'ESUAT ') + '%s%s' % (nume, '' if not lipsa else ' -> lipsesc %r in %r' % (lipsa, got[:200])))
    rau += bool(lipsa)
print(('OK    ' if _ok_put else 'ESUAT ') + 'Tichete.DescarcaFormular scrie cu Put un Byte(), nu un Variant (%r)' % _put)
rau += not _ok_put
import time as _time
print(('OK    ' if _durata < 60 else 'ESUAT ') + 'textele mari (formular ~100 KB) se citesc repede: %.0f s pentru tot testul' % _durata)
rau += _durata >= 60
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % rau)
sys.exit(1 if rau else 0)
