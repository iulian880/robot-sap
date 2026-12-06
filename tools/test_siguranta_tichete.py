"""Siguranta la tichete (v3.70), dupa AFC0004896 (25.11.2026): un tichet PPD cu un fisier nerecunoscut a fost
incarcat ca mass upload S4, VF04 nu a facturat nimic, iar V.21 a dat facturile rularii de dinainte, scrise apoi in
tichet.
  A. La tichete, un fisier care nu e formular invatat nu mai merge la S4: tichetul se sare (fa-l de mana).
     SablonLogica.TichetFaraFormular / MesajTichetFaraFormular, folosite de Flux.FormularDescarcat.
  B. Dupa un pas care creeaza facturi (Creeaza = FACTURA), un ASTEAPTA_SCHIMBARE care nu vede nicio schimbare
     pana la Timeout sec al pasului (nu doar pana la rezerva: o facturare lunga, cu mouse-ul in alta parte, nu arata
     clepsidra; AFC0004815 a schimbat ecranul abia la 10,3 s, rezerva fiind 11 s) opreste robotul inainte de
     citirea facturilor. InterpretorLogica.DupaPasCuFacturi / FacturareFaraEfect, cu SapNavigare.AsteaptaSchimbare
     (panaLaTimeout) si UltimaAsteptareFaraSchimbare, folosite de Flux (ASTEAPTA_SCHIMBARE).
Partea pura ruleaza in LibreOffice; legaturile din Flux / SapNavigare (cer Excel si Windows) se verifica static.
    python3 tools/test_siguranta_tichete.py
"""
import os, re, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(os.path.dirname(AICI), 'vba')
SCR = tempfile.mkdtemp(prefix='test_siguranta_tichete_')
OUT = os.path.join(SCR, 'out.txt')

SYS_ID = '0123456789abcdef0123456789abcdef'

CAZURI_A = [  # (stare recunoastere, sys_id tichet, tichetul se sare?)
    ('NIMIC', SYS_ID, True),           # fisierul PPD din AFC0004896
    ('', SYS_ID, True),                # recunoastere oprita sau fisier necitit
    ('RECUNOSCUT', SYS_ID, False),     # formular invatat (PPT, Spares...)
    ('VARIANTA', SYS_ID, False),       # template de mass upload S4 / POE
    ('NIMIC', '', False),              # fara tichet: fisierul ales de mana merge ca pana acum
    ('NIMIC', '   ', False),
]

CAZURI_B = [  # (Creeaza al pasului de dinainte, fara schimbare vazuta, opreste?)
    ('FACTURA', True, True),           # VF04 F9 fara efect (AFC0004896, pasul 31)
    (' factura ', True, True),
    ('FACTURA', False, False),         # facturarea a schimbat ecranul
    ('COMANDA', True, False),          # B e doar pentru facturi
    ('', True, False),
    ('', False, False),
]

linii = ['Sub Main', '    Dim f As Integer', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT)]
for st, sid, _ in CAZURI_A:
    linii.append('    Print #f, "A" & Chr(9) & CStr(SablonLogica.TichetFaraFormular(%s, %s))' % (vb(st), vb(sid)))
for cr, fara, _ in CAZURI_B:
    linii.append('    Print #f, "B" & Chr(9) & CStr(InterpretorLogica.FacturareFaraEfect(%s, %s))'
                 % (vb(cr), 'True' if fara else 'False'))
for cr, _, _ in CAZURI_B:
    linii.append('    Print #f, "D" & Chr(9) & CStr(InterpretorLogica.DupaPasCuFacturi(%s))' % vb(cr))
linii.append('    Print #f, "M" & Chr(9) & Replace(Replace(SablonLogica.MesajTichetFaraFormular(%s, %s, %s), '
             'Chr(13), "<CR>"), Chr(10), "<LF>")'
             % (vb('AFC0000001'), vb('C:\\Downloads\\RobotSAP-AFC0000001\\(11) 04.11.2026.xlsx'),
                vb('nu seamana cu niciun formular invatat (PPT, S4)')))
linii.append('    Print #f, "M0" & Chr(9) & Replace(Replace(SablonLogica.MesajTichetFaraFormular(%s, %s, ""), '
             'Chr(13), "<CR>"), Chr(10), "<LF>")' % (vb('AFC0000001'), vb('C:\\x\\a.xlsx')))
# v3.72: Approval Framework (doar comanda, needs unblock) + oprire lista la eroare fatala de browser/driver
linii.append('    Print #f, "U1" & Chr(9) & RezultateLogica.MesajDoarComandaUnblock("70180001", "AFC0000002")')
linii.append('    Print #f, "U2" & Chr(9) & RezultateLogica.MesajDoarComandaUnblock("", "AFC0000002")')
linii.append('    Print #f, "U3" & Chr(9) & RezultateLogica.MesajDoarComandaUnblock("70180001", "")')
linii.append('    Print #f, "BF" & Chr(9) & CStr(BrowserLogica.OpresteListaLaEroare("Browser", "Edge are versiunea 158, iar msedgedriver 156")) & Chr(9) & '
             'CStr(BrowserLogica.OpresteListaLaEroare("Browser", "Completeaza ServiceNowUrl")) & Chr(9) & '
             'CStr(BrowserLogica.OpresteListaLaEroare("Browser", "Scriptul din pagina nu a mers")) & Chr(9) & '
             'CStr(BrowserLogica.OpresteListaLaEroare("Tichete", "msedgedriver"))')
linii += ['    Close #f', 'End Sub']

instaleaza({'SablonLogica': os.path.join(VBA, 'SablonLogica.bas'),
            'InterpretorLogica': os.path.join(VBA, 'InterpretorLogica.bas'),
            'RezultateLogica': os.path.join(VBA, 'RezultateLogica.bas'),
            'BrowserLogica': os.path.join(VBA, 'BrowserLogica.bas')},
           {'TestSigurantaTichete': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestSigurantaTichete.Main')
finally:
    curata(['SablonLogica', 'InterpretorLogica', 'RezultateLogica', 'BrowserLogica', 'TestSigurantaTichete'])

if not os.path.exists(OUT):
    print('NU A RULAT', r.stdout[-1500:], r.stderr[-1500:])
    sys.exit(1)
rez = [l.rstrip('\r\n') for l in open(OUT, encoding='utf-8', errors='replace').read().splitlines()]

rele = []
ok = 0


def verifica(cond, mesaj):
    global ok
    if cond:
        ok += 1
    else:
        rele.append(mesaj)


ra = [l.split('\t', 1)[1] for l in rez if l.startswith('A\t')]
rb = [l.split('\t', 1)[1] for l in rez if l.startswith('B\t')]
verifica(len(ra) == len(CAZURI_A), 'A: %d rezultate din %d' % (len(ra), len(CAZURI_A)))
verifica(len(rb) == len(CAZURI_B), 'B: %d rezultate din %d' % (len(rb), len(CAZURI_B)))
for (st, sid, astept), got in zip(CAZURI_A, ra):
    verifica(got == str(astept), 'A TichetFaraFormular(%r, %r) = %s, trebuie %s' % (st, sid, got, astept))
for (cr, fara, astept), got in zip(CAZURI_B, rb):
    verifica(got == str(astept), 'B FacturareFaraEfect(%r, %s) = %s, trebuie %s' % (cr, fara, got, astept))
rd = [l.split('\t', 1)[1] for l in rez if l.startswith('D\t')]
verifica(len(rd) == len(CAZURI_B), 'D: %d rezultate din %d' % (len(rd), len(CAZURI_B)))
for (cr, _, _), got in zip(CAZURI_B, rd):
    astept = cr.strip().upper() == 'FACTURA'
    verifica(got == str(astept), 'B DupaPasCuFacturi(%r) = %s, trebuie %s' % (cr, got, astept))

msg = next((l.split('\t', 1)[1] for l in rez if l.startswith('M\t')), '')
for bucata in ('AFC0000001', '(11) 04.11.2026.xlsx', 'nu seamana cu niciun formular invatat', 'de mana'):
    verifica(bucata in msg, 'mesajul A nu contine %r: %s' % (bucata, msg))
verifica('RobotSAP-AFC0000001' not in msg, 'mesajul A pune toata calea, trebuie doar numele: %s' % msg)
verifica('<LF><LF>' not in msg and '<CR><LF><CR><LF>' not in msg,
         'mesajul A are rand gol: motivul scurt din lista de tichete s-ar taia: %s' % msg)
m0 = next((l.split('\t', 1)[1] for l in rez if l.startswith('M0\t')), '')
verifica('()' not in m0 and 'a.xlsx' in m0, 'mesajul A fara motiv: %s' % m0)


# --- legaturile din codul care cere Excel (static) ---
def sursa(nume):
    return open(os.path.join(VBA, nume), encoding='latin-1').read()


def corp(text, procedura):
    m = re.search(r'^(?:Public |Private )?(Sub|Function) %s\b.*?^End (Sub|Function)' % re.escape(procedura), text,
                  re.M | re.S | re.I)
    return m.group(0) if m else ''


FLUX = sursa('Flux.bas')
SAPN = sursa('SapNavigare.bas')
SABL = sursa('Sabloane.bas')

fd = corp(FLUX, 'FormularDescarcat')
verifica(bool(fd), 'Flux.FormularDescarcat lipseste')
ramura = fd[fd.find('Else', fd.find('Jurnal.Scrie pas, "formular recunoscut')):]
i_gard = ramura.find('SablonLogica.TichetFaraFormular(')
i_s4 = ramura.find('sistem = mSistem')
verifica(i_gard >= 0, 'A: FormularDescarcat nu cheama SablonLogica.TichetFaraFormular pe ramura "nerecunoscut"')
verifica(i_gard >= 0 and i_s4 >= 0 and i_gard < i_s4,
         'A: verificarea tichetului trebuie inainte de trecerea pe sistemul fara formular (S4)')
bloc_a = ramura[i_gard:i_s4] if i_gard >= 0 and i_s4 > i_gard else ''
verifica('Err.Raise ERR_CONFIG' in bloc_a and 'SablonLogica.MesajTichetFaraFormular(' in bloc_a,
         'A: tichetul cu fisier nerecunoscut trebuie oprit cu Err.Raise ERR_CONFIG si MesajTichetFaraFormular')
verifica('mTichetSysId' in bloc_a, 'A: verificarea trebuie sa foloseasca mTichetSysId (tichetul deschis)')
verifica('Sabloane.MotivNerecunoscut()' in bloc_a, 'A: mesajul trebuie sa spuna de ce nu e recunoscut')
verifica(bool(re.search(r'^Public Function MotivNerecunoscut\(\) As String', SABL, re.M)),
         'A: lipseste Sabloane.MotivNerecunoscut')

i_as = FLUX.find('Case "ASTEAPTA_SCHIMBARE"')
i_urm = FLUX.find('Case "TASTE_PANA_LA"', i_as)
bloc_b = FLUX[i_as:i_urm] if i_as >= 0 and i_urm > i_as else ''
verifica('InterpretorLogica.FacturareFaraEfect(mTipCreeazaAnterior, SapNavigare.UltimaAsteptareFaraSchimbare())'
         in bloc_b, 'B: ASTEAPTA_SCHIMBARE nu verifica facturarea fara efect')
i_f = bloc_b.find('FacturareFaraEfect')
verifica(i_f >= 0 and 'Err.Raise ERR_CONFIG' in bloc_b[i_f:i_f + 600], 'B: facturarea fara efect trebuie sa opreasca')
verifica(bloc_b.rfind('SapNavigare.AsteaptaSchimbare(h, liniste, rezerva') < i_f,
         'B: verificarea trebuie dupa asteptarea cu rezerva (ramura AsteptareInteligenta)')
apel = re.search(r'SapNavigare\.AsteaptaSchimbare\(h, liniste, rezerva, timeoutSec, descriere, plafonCuCursor, "", _\s*'
                 r'InterpretorLogica\.DupaPasCuFacturi\(mTipCreeazaAnterior\)\)', bloc_b)
verifica(bool(apel), 'B: dupa un pas cu facturi, asteptarea trebuie sa mearga pana la Timeout sec (panaLaTimeout)')
verifica(bool(re.search(r'mTipCreeazaAnterior = mTipCreeazaPas\s*\n\s*mTipCreeazaPas = ', FLUX)),
         'B: Flux trebuie sa tina tipul pasului de dinainte (mTipCreeazaAnterior = mTipCreeazaPas)')
verifica(len(re.findall(r'mTipCreeazaAnterior = ""', FLUX)) >= 1 and len(re.findall(r'mTipCreeazaPas = ""', FLUX)) >= 1,
         'B: tipurile Creeaza trebuie golite la inceputul rularii')

aschimb = corp(SAPN, 'AsteaptaSchimbare')
verifica(bool(re.search(r'^Public Function UltimaAsteptareFaraSchimbare\(\) As Boolean', SAPN, re.M)),
         'B: lipseste SapNavigare.UltimaAsteptareFaraSchimbare')
verifica(aschimb.count('mFaraSchimbare = True') == 2,
         'B: mFaraSchimbare = True trebuie pus doar la rezerva din bucla si la timeout cu panaLaTimeout')
verifica('Optional ByVal panaLaTimeout As Boolean = False' in aschimb, 'B: lipseste parametrul panaLaTimeout')
verifica('rezervaMs > 0 And Not panaLaTimeout' in aschimb,
         'B: cu panaLaTimeout, rezerva nu trebuie sa incheie asteptarea')
i_vt = aschimb.find('VerificaTimp:')
i_raise = aschimb.find('Err.Raise ERR_TIMEOUT', i_vt)
bucata_vt = aschimb[i_vt:i_raise] if 0 <= i_vt < i_raise else ''
verifica('If panaLaTimeout And Not schimbat And Not vazutOcupat Then' in bucata_vt and 'mFaraSchimbare = True' in bucata_vt
         and 'Exit Do' in bucata_vt,
         'B: la timeout fara nicio schimbare si fara clepsidra (panaLaTimeout), asteptarea se incheie cu mFaraSchimbare, '
         'fara ERR_TIMEOUT; cu clepsidra vazuta ramane ERR_TIMEOUT (SAP inca lucreaza)')
i_reset = aschimb.find('mFaraSchimbare = False')
i_captura = aschimb.find('If Not Captura(h, anterior')
verifica(0 <= i_reset < i_captura, 'B: mFaraSchimbare se goleste la inceputul asteptarii (inainte de prima captura)')
i_true = aschimb.find('mFaraSchimbare = True')
fragment = aschimb[max(0, i_true - 250):i_true]
verifica('rezervaMs' in fragment and 'Not ocupat' in fragment,
         'B: mFaraSchimbare = True doar in bucla, cand rezerva a expirat fara schimbare (nu la ecran necitit)')

# --- v3.72: Approval Framework (needs unblock), oprire lista la browser/driver si PPT_PTDE ---
u1 = next((l.split('\t', 1)[1] for l in rez if l.startswith('U1\t')), '')
u2 = next((l.split('\t', 1)[1] for l in rez if l.startswith('U2\t')), '')
u3 = next((l.split('\t', 1)[1] for l in rez if l.startswith('U3\t')), '')
verifica('70180001' in u1 and 'AFC0000002' in u1 and 'needs unblock' in u1, 'U1 mesaj unblock: %s' % u1)
verifica('AFC0000002' in u2 and 'needs unblock' in u2, 'U2 mesaj fara nr comanda: %s' % u2)
verifica('70180001' in u3 and 'needs unblock' in u3 and 'tichetul' not in u3, 'U3 mesaj fara tichet: %s' % u3)
bf = next((l.split('\t')[1:] for l in rez if l.startswith('BF\t')), [])
verifica(bf == ['True', 'True', 'False', 'False'], 'BF OpresteListaLaEroare: %r' % (bf,))

i_cc = FLUX.find('Case "CONFIRMA_COMANDA"')
i_cc_end = FLUX.find('Case "ASTEAPTA_SCHIMBARE"', i_cc)
bloc_cc = FLUX[i_cc:i_cc_end] if 0 <= i_cc < i_cc_end else ''
verifica('Approval Framework' in bloc_cc and 'TrateazaApprovalFramework' in bloc_cc,
         'v3.72: CONFIRMA_COMANDA trebuie sa prinda popup-ul Approval Framework si sa cheme TrateazaApprovalFramework')
taf = corp(FLUX, 'TrateazaApprovalFramework')
tda = corp(FLUX, 'TreciDeApprovalFramework')
verifica('TreciDeApprovalFramework(hPopup, pas)' in taf and 'CitesteComandaDinVa03' in taf
         and 'IntoarceLaEasyAccessDupaUnblock' in taf and 'RezultateLogica.MesajDoarComandaUnblock(nrComanda, mTichet, mClientCurent)' in taf
         and 'ScrieRezultat "COMANDA"' in taf and 'ScrieRezultat "DE VERIFICAT"' in taf,
         'v3.72/v3.77: TrateazaApprovalFramework trebuie sa treaca de popup, citeasca /nVA03, revina la Easy Access si scrie COMANDA + DE VERIFICAT cu clientul')
# v3.77: ENTER repetat pana se inchide fereastra (AFC0007883), alt popup = oprire, comanda altui tichet = DE VERIFICAT
# v4.09: prima apasare pe o fereastra e TAB ENTER, apoi ENTER (InterpretorLogica.TasteApprovalFramework, test_comanda_blocata)
verifica('Tastatura.ApasaTaste taste, h' in tda and 'InterpretorLogica.TasteApprovalFramework(peAceeasi)' in tda and 'peAceeasi >= 3' in tda and 'apasari >= 6' in tda
         and 'ClepsidraPeFereastra' in tda and 'IsWindowVisible(h)' in tda and 'EstePopupAsteptat(hNou, "Approval Framework")' in tda
         and 'Err.Raise ERR_FEREASTRA' in tda,
         'v3.77: TreciDeApprovalFramework trebuie sa repete ENTER (max 3 pe aceeasi fereastra, 6 in total) si sa se opreasca la alt popup')
verifica('RezultateLogica.TichetCuComanda(RanduriRezultate(), nrComanda, mTichet)' in taf and 'mAprobare = RezultateLogica.LinieAprobare' in taf,
         'v3.77: comanda din VA03 verificata fata de Rezultate; linia de aprobare pentru raportul final')
verifica('If InStr(1, valoare, "{F:AG-Nr", vbTextCompare) > 0 Then mClientCurent = Trim$(text)' in FLUX,
         'v3.77: clientul (Sold-to) retinut din pasul cu {F:AG-Nr}')
dt = corp(FLUX, 'DeschideTichet')
verifica('If Not BrowserLogica.StareTichetOpen(Tichete.UltimaStareCod()) Then' in dt and 'ConfirmaStareTichet numar, pas' in dt
         and dt.index('ConfirmaStareTichet') < dt.index('Tichete.DescarcaFormular'),
         'v3.77: tichetul care nu e Open se confirma inainte de descarcarea formularului')
# v3.78: redeschis (Resolved -> Open) = sarit inainte de orice; in asteptarea aprobarii = sarit fara intrebare
verifica('BrowserLogica.TichetRedeschis(Tichete.UltimaStareCod(), Tichete.UltimaRezolvare())' in dt
         and 'Err.Raise ERR_OPRIRE, "Flux", BrowserLogica.MESAJ_REDESCHIS' in dt
         and dt.index('TichetRedeschis') < dt.index('AprobareInAsteptare(numar, pas)') < dt.index('ConfirmaStareTichet numar, pas')
         < dt.index('Tichete.ArataTichet') < dt.index('Tichete.DescarcaFormular'),
         'v3.78: redeschis -> oprire inainte de aprobare, confirmare, pagina si formular; in asteptare -> sarit inainte de confirmare')
sdo = corp(FLUX, 'ScrieDiagnosticOprire')
verifica('If Not mDryRun Then ScrieRezultat "SARIT", BrowserLogica.MESAJ_REDESCHIS, tichet' in sdo,
         'v3.78: tichetul redeschis primeste randul SARIT cu mesajul exact')
fd = corp(FLUX, 'FormularDescarcat')
verifica(0 <= fd.find('VerificaJackR') < fd.find('If AprobareServiceNow(sistem, pas) Then Exit Sub') < fd.find('SchimbaSistem')
         < fd.find('Binder.FaBinder'),
         'v3.78: aprobarea ServiceNow dupa VerificaJackR, inainte de schimbarea sistemului, binder si SAP')
asn = corp(FLUX, 'AprobareServiceNow')
# iesirile fara oprire: nu e EP1 / nu e Internal User-ul din Config / aprobat; orice alta stare opreste tichetul
verifica('If stare = BrowserLogica.APROBARE_APROBAT Then Exit Function' in asn and asn.count('Exit Function') == 3
         and 'Tichete.InitiazaAprobare(mTichet, mTichetSysId, approver, comentariu, mDryRun, confirma)' in asn
         and 'InternalUserPotrivit(mTichetInternalUser, user)' in asn and 'AprobareServiceNow = True' in asn,
         'v3.78: doar APROBAT trece mai departe (in SAP); restul se opreste sau sare tichetul; Test = fara Request Approval')
# v3.83: AprobareInternalUser = lista de nume; la import lista veche se uneste cu cea presetata (pe Comun si pe sisteme)
IMP = sursa('Importa.bas')
ic = corp(IMP, 'ImportaConfig')
vi = corp(IMP, 'ValoareImportata')
_preset = re.search(r"'AprobareInternalUser': '([^']*)'", open(os.path.join(AICI, 'build_v3.py'), encoding='utf-8').read())
verifica('Private Const CHEI_LISTA_UNITA As String = ";AprobareInternalUser;"' in IMP
         and 'ws.Cells(r, Setari.COL_COMUN).Value = ValoareImportata(k, it(0), ws.Cells(r, Setari.COL_COMUN).Value)' in ic
         and 'ws.Cells(r, c).Value = ValoareImportata(k, d(cap), ws.Cells(r, c).Value)' in ic
         and 'BrowserLogica.UnesteListaNume(CStr(valVeche), CStr(valNoua))' in vi and 'CHEI_LISTA_UNITA' in vi
         and _preset is not None and len([x for x in _preset.group(1).split(';') if x.strip()]) >= 2,
         'v3.83: AprobareInternalUser presetat cu mai multe nume; la import lista veche se uneste cu cea noua')
verifica('If Len(mMesajUnblock) > 0 Or Len(mMesajAprobareSN) > 0 Then Exit Do' in FLUX
         and 'SFARSIT (APROBARE SERVICENOW)' in FLUX and 'mMesajAprobareSN = ""' in FLUX,
         'v3.78: tichetul oprit pentru aprobare iese din pasi, iar lista trece la urmatorul')
TIC = open(os.path.join(AICI, '..', 'vba', 'Tichete.bas'), encoding='latin-1').read()
ia = corp(TIC, 'InitiazaAprobare')
verifica(ia.find('If test Then') < ia.find('ScriptAprobareTrimite') and 'InchideAprobare numar' in ia
         and 0 <= ia.find('IntrebareCuTimp(intrebare') < ia.find('If Not BrowserLogica.TrimiteDupaRaspuns(raspuns) Then')
         < ia.find('ScriptAprobareTrimite') and 'BrowserLogica.SursaRaspunsAprobare(raspuns)' in ia
         and 'Trimit automat in " & BrowserLogica.SECUNDE_CONFIRMARE_APROBARE & " s daca nu apesi nimic.' in ia,
         'v3.78: Request Approval doar in Real, dupa Da sau 60 s fara clic (scris in Log); Nu = fereastra inchisa cu X')
ict = corp(TIC, 'IntrebareCuTimp')
verifica('MessageBoxTimeoutW(0, StrPtr(text), StrPtr(titlu)' in ict and 'secunde * 1000' in ict and 'MsgBox(text, stil, titlu)' in ict
         and 'Public Declare PtrSafe Function MessageBoxTimeoutW Lib "user32"' in sursa('WinAPI.bas'),
         'v3.78: intrebarea cu timp limita prin MessageBoxTimeoutW, cu MsgBox fara timp ca rezerva')
cst = corp(FLUX, 'ConfirmaStareTichet')
verifica('Tichete.IntrebareCuTimp(' in cst and 'BrowserLogica.SECUNDE_INTREBARE_STARE' in cst
         and 'BrowserLogica.ProceseazaDupaRaspunsStare(raspuns)' in cst and 'vbYesNo + vbDefaultButton2' in ict
         and 'Err.Raise ERR_OPRIRE' in cst and 'SARIT_NECONFIRMAT' in cst and 'Oprit de utilizator (' not in cst,
         'v3.77 / v3.79 (N5): confirmarea starii: implicit Nu, 60 s fara clic = Nu; Nu sare tichetul (lista continua)')
rf = corp(FLUX, 'RuleazaFlux')
i_opr = rf.find('OprireRulare:')
bloc_opr = rf[i_opr:] if i_opr >= 0 else ''
verifica('ScrieDiagnosticOprire pas, descr' in bloc_opr and 'PastreazaListaOprita' in bloc_opr
         and 'BrowserLogica.TicheteDupa(Join(coada, ", "), idxLista)' in bloc_opr
         and bloc_opr.index('tichetProb = ') < bloc_opr.index('mTichetDinLista = ""'),
         'v3.77: la oprire: diagnostic in Log/Rezultate si lista ramasa pastrata pentru Continua lista')
i_te = rf.find('TrateazaEroareTichetLista:')
verifica(i_te >= 0 and 'ScrieDiagnosticOprire' in rf[i_te:rf.find('Eroare:', i_te)],
         'v3.77: problema unui tichet din lista scrie si ea diagnosticul')
sd = corp(FLUX, 'ScrieDiagnosticOprire')
verifica('On Error Resume Next' in sd and 'ScrieRezultat "OPRIT"' in sd and 'If mDryRun Or Len(tichet) = 0 Or doarLog Then Exit Sub' in sd
         and 'ScrieRezultat "SARIT"' in sd and 'DIAGNOSTIC documente' in sd and 'stare la preluare' in sd,
         'v3.77: diagnosticul nu opreste nimic, scrie OPRIT doar in Real si cu tichet')
verifica('continuare = (mContCerere And mDeLa = 0 And Len(listaTichete) > 0)' in rf and 'If mDeLa = 0 Then UitaListaOprita' in rf
         and rf.index('reusiteLista = mContReusite') < rf.index('If mDeLa = 0 Then UitaListaOprita'),
         'v3.77: Continua lista preia raportul de dinainte; o rulare noua uita lista oprita')
INTERF = open(os.path.join(AICI, '..', 'vba', 'Interfata.bas'), encoding='latin-1').read()
cl = corp(INTERF, 'ContinuaListaTichete')
verifica('Flux.PregatesteContinuareLista oprit, opritInca' in cl and 'CurataOprirePentruTichetNou True' in cl
         and cl.index('PregatesteContinuareLista') < cl.index('CurataOprirePentruTichetNou True') < cl.index('Flux.RuleazaFlux'),
         'v3.77: Continua lista: SARIT si raportul inainte de golirea starii, apoi rularea')
verifica('BrowserLogica.OpresteListaLaEroare(srcErr, descr)' in FLUX,
         'v3.72: Eroare din Flux trebuie sa opreasca lista la erori fatale de browser/driver')
verifica('"PPT_PTDE"' in SABL, 'v3.72: Sabloane.bas trebuie sa trateze PPT_PTDE ca formular PT manual')

# ---- v3.79 (auditul v3.78) ----
cn = corp(FLUX, 'CitesteNumar')
verifica('VerificaDocumentAltTichet tip, nr, pas' in cn and cn.index('VerificaDocumentAltTichet') < cn.index('ScrieRezultat tip, nr'),
         'v3.79 (C1): CITESTE verifica numarul fata de Rezultate inainte sa-l ia (factura altui tichet = oprire)')
vd = corp(FLUX, 'VerificaDocumentAltTichet')
verifica('If mDryRun Or Len(mTichet) = 0 Then Exit Sub' in vd and 'RezultateLogica.TichetCuDocument(RanduriRezultate(), tip, nr, mTichet)' in vd
         and 'Err.Raise ERR_CONFIG' in vd and 'RezultateLogica.MesajDocumentAltTichet' in vd,
         'v3.79 (C1): doar in Real si cu tichet; numarul altui tichet = ERR_CONFIG cu mesajul clar')
ce = corp(FLUX, 'CitesteExport')
verifica('VerificaDocumentAltTichet IIf(variabila = "COMENZI", "COMANDA", "FACTURA"), parti(r), pas' in ce
         and ce.index('VerificaDocumentAltTichet') < ce.index('ScrieRezultat tip, parti(r)'),
         'v3.79 (C1): exportul (V.21) verifica fiecare numar inainte sa-l scrie in Rezultate')
fd2 = corp(FLUX, 'FormularDescarcat')
verifica('VerificaDejaProcesat dryRun' in fd2 and fd2.index('VerificaDejaProcesat dryRun') < fd2.index('AprobareServiceNow(sistem, pas)')
         and fd2.index('VerificaDejaProcesat dryRun') < fd2.index('Binder.FaBinder') and 'TichetProcesat(mTichet)' not in fd2,
         'v3.79 (I2): tichetul deja procesat se verifica inainte de aprobarea ServiceNow si de binder')
verifica('Ep1.VerificaMediu pas' in fd2 and fd2.index('Ep1.VerificaMediu pas') < fd2.index('Binder.FaBinder'),
         'v3.79 (I5): verificarea EP1 (Python + pypdf, Outlook, dosarul) inainte de binder si SAP')
vf = corp(FLUX, 'VerificaFormular')
i_av = vf.find('avertizare = Sabloane.AvertizareRanduri(text)')
verifica(i_av >= 0 and 'AduExcelInFata' in vf[i_av:] and 'vbSystemModal' in vf[i_av:],
         'v3.79 (I4): avertismentul despre randuri vine deasupra (nu in spatele Edge-ului)')
verifica('intreTichete = True' in rf and rf.index('intreTichete = True') < rf.index('AsteaptaIntreTichete PauzaIntreTichete()')
         and 'If mModLista And Not intreTichete And Not EsteOprireUtilizator' in rf
         and 'dupaInchidere = (intreTichete Or mTichetInchis)' in rf,
         'v3.79 (I1): oprirea in pauza dintre tichete sau dupa inchidere e recunoscuta')
i_opr2 = rf.find('OprireRulare:')
bo = rf[i_opr2:]
verifica('If documentCreat Then ScrieRezultatSigur "DE VERIFICAT"' in bo
         and bo.index('If intreTichete Then') < bo.index('If documentCreat Then ScrieRezultatSigur "DE VERIFICAT"')
         and 'PastreazaListaOprita "", ramase' in bo,
         'v3.79 (I1): dupa un tichet terminat: fara DE VERIFICAT / OPRIT, Continua lista nu sare nimic')
i_te2 = rf.find('TrateazaEroareTichetLista:')
verifica('If mTichetInchis Then' in rf[i_te2:i_te2 + 400] and 'tichetNumarat = True' in rf,
         'v3.79 (I1): o eroare dupa inchiderea tichetului (lista) il numara rezolvat, o singura data')
it = corp(FLUX, 'InchideTichetul')
verifica('mTichetInchis = True' in it and it.index('Tichete.InchideTichet') < it.index('mTichetInchis = True'),
         'v3.79 (I1): tichetul e marcat inchis abia dupa inchiderea reusita')
pcl = corp(FLUX, 'PregatesteContinuareLista')
verifica('If Len(Trim$(tichet)) = 0 Then' in pcl and pcl.index('If Len(Trim$(tichet)) = 0 Then') < pcl.index('ScrieRezultatSigur "SARIT"'),
         'v3.79 (I1): Continua lista fara tichet oprit nu scrie SARIT si nu numara nimic')
dt = corp(FLUX, 'DeschideTichet')
verifica('Tichete.NumereDejaPeTichet(sysId)' in dt and dt.index('Tichete.NumereDejaPeTichet') < dt.index('Tichete.DescarcaFormular')
         and dt.index('Tichete.NumereDejaPeTichet') < dt.index('ConfirmaStareTichet') and 'BrowserLogica.MesajNumerePeTichet' in dt,
         'v3.79: tichetul cu Sales Order / Invoice / Credit Note Numbers completate se sare inainte de formular si SAP')
verifica('BrowserLogica.MARCAJ_NUMERE_PE_TICHET' in sd,
         'v3.79: tichetul cu numere deja completate primeste randul SARIT (nu OPRIT)')
EP1 = sursa('Ep1.bas')
fm = corp(EP1, 'FacturaDinMail')
verifica('If cod = 2 Then PdfNecitit' in fm and 'Now >= limita' in fm and 'MailFacturaMin' in fm,
         'v3.79 (I3): FACTURA_MAIL asteapta mailul MailFacturaMin minute; un PDF necitit verifica pypdf')
pn = corp(EP1, 'PdfNecitit')
verifica('Binder.RuleazaPython("mediu") = 3' in pn and 'Err.Raise ERR_CONFIG' in pn,
         'v3.79 (I3): fara pypdf, FACTURA_MAIL se opreste imediat, cu mesajul corect')
vm = corp(EP1, 'VerificaMediu')
verifica('Binder.RuleazaPython("mediu")' in vm and 'Outlook.Application' in vm and 'Binder.DosarSpares()' in vm,
         'v3.79 (I5): verificarea EP1 inainte de SAP: Python + pypdf, Outlook, dosarul tichetelor')
verifica(vm.index('If mMediuOk Then') < vm.index('Binder.RuleazaPython("mediu")')
         and vm.index('mMediuOk = True') > vm.rindex('Err.Raise ERR_CONFIG, "Ep1", "dosarul nu exista"')
         and vm.index('mMediuOk = True') < vm.index('FaraOutlook:')
         and 'Ep1.UitaMediu' in corp(sursa('Binder.bas'), 'UitaDependintele')
         and 'UitaMediu' in corp(EP1, 'FacturaDinMail'),
         'v3.100: verificarea EP1 o data pe sesiune; o lipsa (pypdf, Outlook) gasita mai tarziu o reface')
TIC2 = sursa('Tichete.bas')
itc = corp(TIC2, 'InchideTichet')
verifica('BrowserLogica.AceleasiFacturi(p(1), facturi)' in itc and itc.index('AceleasiFacturi') < itc.index('CorpInchidere(facturi, 1, camp)'),
         'v3.79 (N3): la reluarea inchiderii, numerele si comentariul nu se scriu a doua oara')
WIN = sursa('WinAPI.bas')
cr = corp(WIN, 'Cronometru')
verifica('QueryPerformanceCounter(c)' in cr and 'QueryPerformanceFrequency(mFrecventa)' in cr,
         'v3.79 (N1): ceasul robotului nu mai sare la miezul noptii')
verifica('Timer' not in sursa('Browser.bas').replace('Timeout', ''),
         'v3.79 (N1): Browser nu mai foloseste Timer (revine la 0 la miezul noptii)')
JUR = sursa('Jurnal.bas')
ar = corp(JUR, 'ArhiveazaDacaMare')
verifica('On Error GoTo Gata' in ar and ar.index('Capturi.ScrieText') < ar.index('.Delete') and 'FileLen(cale) = 0' in ar
         and 'If idxLista = 0 Then Jurnal.ArhiveazaDacaMare' in rf,
         'v3.79 (N4): Log-ul se arhiveaza la pornire; randurile se sterg doar dupa ce fisierul s-a scris')
verifica('PastreazaRaport(text)' in corp(FLUX, 'AfiseazaRaportLista') and 'RezultateLogica.TextScurtPentruMesaj' in corp(FLUX, 'AfiseazaRaportLista')
         and 'Raportul ultimei liste|Interfata.ArataRaportLista' in INTERF,
         'v3.79 (N7): raportul listei se pastreaza (Log, fisier) si se redeschide din meniu')
verifica('"PasCuPas"' not in sursa('Setari.bas') and '"MarimeCalup"' not in sursa('Setari.bas')
         and "CHEI_SCOASE = {'PasCuPas', 'MarimeCalup'}" in open(os.path.join(AICI, 'build_v3.py'), encoding='utf-8').read(),
         'v3.79 (N9): cheile nefolosite PasCuPas si MarimeCalup nu mai sunt in Config')

# --- v4.04: SENTRY pregateste din timp cel mult 4 tichete, doar citire ---
SEN = sursa('Sentry.bas')
pg = corp(SEN, 'Pregateste')
ptc = corp(SEN, 'PregatesteTichet')
rpg = corp(SEN, 'RecunoastePregatit')
ie1 = corp(SEN, 'InfoEp1')
vop = corp(SEN, 'VerificaOcrPregatite')
npg = corp(SEN, 'NoteazaPregatire')
verifica(all([pg, ptc, rpg, ie1, vop, npg]), 'v4.04: procedurile pregatirii din timp lipsesc din Sentry')
_pregatire = pg + ptc + rpg + ie1 + vop + npg
for _scriere in ('AssignToMe', 'InchideTichet', 'InitiazaAprobare', 'PornesteDinSentry', 'Tastatura.', 'SapNavigare.',
                 'ScrieRezultat', 'ArataTichet', 'Flux.'):
    verifica(_scriere not in _pregatire, 'v4.04: pregatirea din timp e doar citire, dar foloseste %s' % _scriere)
tic = corp(SEN, 'Tic')
verifica('And Not lucrat Then pregatit = Pregateste()' in tic and 'IIf(lucrat Or pregatit, SECUNDE_DUPA_TICHET' in tic,
         'v4.04: pregatirea doar cand Sentry nu a pornit un tichet la aceasta verificare')
verifica(all(x in pg for x in ('If mPauza Then Exit Function', 'Interfata.OprireNeterminata()',
                                'SecundeInactiv() < SECUNDE_INACTIV_PREGATIRE', 'BrowserLogica.NrPregatiteSentry'))
         and pg.index('SecundeInactiv()') < pg.index('PregatesteTichet linie')
         and 'BrowserLogica.DePregatitSentry(mClasificate, mSarite, mPregatite, n)' in pg,
         'v4.04: pregatirea doar pe Sentry pornit (nu pe pauza), fara oprire neterminata, dupa 20 s fara mouse, cel mult n')
verifica('Public Const PREGATITE_MAX As Long = 4' in sursa('BrowserLogica.bas')
         and '"SentryPregatite", "4", "NUM"' in sursa('Setari.bas'),
         'v4.04: cel mult 4 tichete pregatite din timp (cererea utilizatorului), Config SentryPregatite = 4')
verifica('Resume Necitit' in ptc and ptc.index('Necitit:') < ptc.index('On Error Resume Next', ptc.index('Necitit:')),
         'v4.04: o eroare la pregatire nu face bucla in handler (Resume, apoi On Error Resume Next)')
iut = corp(SEN, 'IncearcaUnTichet')
verifica('BrowserLogica.ProblemaPregatireSentry(mPregatite, linie)' in iut
         and iut.index('ProblemaPregatireSentry') < iut.index('Tichete.IntrebareCuTimp')
         and iut.index('ProblemaPregatireSentry') < iut.index('Tichete.AssignToMe')
         and iut.index('If Setari.CfgBoolOptional("DryRun", True)') < iut.index('ProblemaPregatireSentry'),
         'v4.04: in Real, un tichet cu problema la pregatire nu se ia (nici Assign to me), inainte de anunt')
cau = corp(SEN, 'Cauta')
verifica('BrowserLogica.CuratePregatiteSentry(mPregatite, clas)' in cau and 'UitaPregatiri BrowserLogica.ScoasePregatiteSentry' in cau
         and cau.index('If Len(eroare) > 0 Then Exit Sub') < cau.index('CuratePregatiteSentry'),
         'v4.04: dupa o cautare reusita, pregatirile tichetelor schimbate sau iesite din liste se uita')
verifica('Tichete.UitaToatePregatirile' in corp(SEN, 'Porneste') and 'mPregatite = ""' in corp(SEN, 'Porneste'),
         'v4.04: la pornirea Sentry, pregatirile de dinainte se sterg')
dfo = corp(TIC2, 'DescarcaFormular')
verifica('pregatit = FormularPregatit(atasament, numar)' in dfo
         and dfo.index('FormularPregatit(') < dfo.index('DescarcaAtasamentFormular(')
         and 'OCR_PREGATIT, cale & "." & OCR_PREGATIT' in dfo and 'UitaPregatirea numar' in dfo
         and dfo.index('VerificaAtasament atasament, numar') < dfo.index('FormularPregatit('),
         'v4.04: robotul ia formularul (si OCR-ul) pregatit de Sentry pentru acelasi atasament')
fpr = corp(TIC2, 'FormularPregatit')
verifica('If Len(gasit) > 0 Then Exit Function' in fpr and 'OCR_PREGATIT' in fpr,
         'v4.04: dosarul de pregatire cu mai multe fisiere -> robotul descarca din nou')
BIN = sursa('Binder.bas')
ccp = corp(BIN, 'CampuriCererePdf')
verifica('OcrPregatit(cale & "." & Tichete.OCR_PREGATIT)' in ccp and ccp.index('OcrPregatit(') < ccp.index('AsteaptaPython(')
         and 'If Left$(rez, 3) = "OK" & vbTab Then' in ccp,
         'v4.04: OCR-ul pregatit de Sentry se foloseste doar daca e OK; altfel robotul face OCR-ul')
pof = corp(BIN, 'PornesteOcrInFundal')
verifica('If Not NoteazaDependinte() Then Exit Function' in pof and ', 0, False' in pof,
         'v4.04: OCR-ul din fundal porneste ascuns, fara sa astepte, doar cu Tesseract instalat')
dr = corp(SABL, 'DeschideRegistru')
ir = corp(SABL, 'InchideRegistru')
aia = corp(SABL, 'ActiveazaInapoi')
verifica('ActiveazaInapoi' in dr and 'ActiveazaInapoi' in ir and 'ThisWorkbook.Activate' not in dr + ir
         and 'If mInFundal And Not mActivFundal Is Nothing Then' in aia and 'mActivFundal.Activate' in aia,
         'v4.04: recunoasterea pentru Sentry lasa activ registrul la care lucrezi (la deschidere si la inchidere)')
rif = corp(SABL, 'RecunoasteInFundal')
verifica('Set mActivFundal = Application.ActiveWorkbook' in rif and 'mInFundal = True' in rif
         and rif.count('mInFundal = False') == 2 and rif.count('Set mActivFundal = Nothing') == 2,
         'v4.04: RecunoasteInFundal tine minte registrul activ si pune la loc semnul si la eroare')

# --- v4.05: FACTURA_MAIL amanat (Config FacturaMailInFundal): tichetul urmator cat se asteapta mailul facturii ---
FLX = sursa('Flux.bas')
verifica('"FacturaMailInFundal", "NU", "DANU"' in sursa('Setari.bas'),
         'v4.05: amanarea FACTURA_MAIL e oprita implicit (Config FacturaMailInFundal = NU)')
amf = corp(FLX, 'AmanaFacturaMail')
verifica(bool(amf) and 'If Not mModLista Or mDryRun Or mSentry Or Len(mUrmatorulDinLista) = 0 Then Exit Function' in amf
         and 'Setari.CfgBoolOptional("FacturaMailInFundal", False)' in amf
         and amf.index('MotivFaraAmanare(') < amf.index('mMailOdata = True') < amf.index('ExecutaPas "-", "", "FACTURA_MAIL"')
         and amf.index('If Not mMailLipsa Then') < amf.index('PuneAmanat v, r, sarite'),
         'v4.05: se amana doar in liste reale (nu Sentry), cu un tichet dupa, cu Config DA, dupa o cautare fara mail')
mfa = corp(FLX, 'MotivFaraAmanare')
verifica('Binder.SISTEM_SPARES' in mfa and 'Sabloane.EsteIntercompany()' in mfa and 'mIcNr > 1' in mfa
         and 'Ep1Logica.PasDupaMailAmanabil(act)' in mfa and 'Len(mTichetSysId) = 0' in mfa,
         'v4.05: doar EP1, cu tichet, fara Intercompany cu mai multe formulare, si dupa FACTURA_MAIL doar pasi fara SAP')
rff = corp(FLX, 'RuleazaFlux')
verifica('If AmanaFacturaMail(v, r, sarite, valoare, pas, mailFacut) Then' in rff
         and 'If Not mailFacut Then ExecutaPas fer, titlu, act, valoare, timeoutSec, pas' in rff
         and rff.index('AmanaFacturaMail(') < rff.index('If Not mailFacut Then ExecutaPas'),
         'v4.05: FACTURA_MAIL amanat sau gasit la prima cautare nu se mai executa o data')
verifica(rff.index('Set mAmanate = Nothing') < rff.index('IncepeTichetLista:'),
         'v4.05: o rulare noua porneste fara tichete amanate')
_cl = rff[rff.index('ContinuaLista:'):rff.index('FinalRulare:')]
verifica(_cl.index('intreTichete = True') < _cl.index('TerminaAmanate False') < _cl.index('AsteaptaIntreTichete')
         and _cl.index('TerminaAmanate True') > _cl.index('GoTo IncepeTichetLista'),
         'v4.05: tichetele amanate se termina intre tichete (o cautare) si la sfarsitul listei (asteptare), ca oprire intre tichete')
_op = rff[rff.index('OprireRulare:'):]
verifica('textAmanate = InchideAmanateLaOprire(nProblemeLista, problemeLista)' in _op
         and _op.index('CutieNeagra.Elibereaza') < _op.index('InchideAmanateLaOprire') < _op.index('PastreazaListaOprita')
         and 'mesajOprire = mesajOprire & vbCrLf & vbCrLf & textAmanate' in _op,
         'v4.05: la o oprire, tichetele amanate primesc DE VERIFICAT si apar in raport si in mesajul de oprire')
_am = _op[:_op.index('mesajOprire =')]
verifica(_am.index('ScrieDiagnosticOprire') < _am.index('InchideAmanateLaOprire'),
         'v4.05: DE VERIFICAT pentru tichetul curent se scrie inainte de cele amanate (mTichet / mCale ale lui)')
iao = corp(FLX, 'InchideAmanateLaOprire')
verifica('ScrieRezultat "DE VERIFICAT"' in iao and 'mTichet = salvTichet' in iao and 'Set mAmanate = Nothing' in iao,
         'v4.05: InchideAmanateLaOprire scrie DE VERIFICAT pentru fiecare si pune la loc tichetul curent')
exp = corp(FLX, 'ExecutaPas')
_fm = exp[exp.index('Case "FACTURA_MAIL"'):exp.index('Case "BINDER_FINAL"')]
verifica(_fm.index('mMailOdata = False') < _fm.index('Ep1.FacturaDinMail(') and 'mailOdata, mailPana' in _fm,
         'v4.05: modul unei singure cautari se consuma inainte de FACTURA_MAIL (o eroare nu-l lasa pentru alt tichet)')
ta = corp(FLX, 'TerminaAmanat')
verifica('Resume Problema' in ta and ta.index('Problema:') < ta.index('On Error Resume Next', ta.index('Problema:'))
         and 'If mTichetInchis Then' in ta and 'ScrieRezultat "DE VERIFICAT"' in ta and 'mMailOdata = Not laSfarsit' in ta
         and 'mMailLimita = CDate(e(A_LIMITA))' in ta,
         'v4.05: tichetul amanat: o cautare intre tichete, asteptare pana la limita lui la sfarsit; eroarea fara bucla, DE VERIFICAT')
tas = corp(FLX, 'TerminaAmanate')
verifica('InchideAmanateLaOprire(nProb, prob)' in tas and 'Err.Raise ERR_OPRIRE' in tas and 'reusite = reusite + 1' in tas,
         'v4.05: OPRESTE la un tichet amanat: cele ramase primesc DE VERIFICAT, apoi lista se opreste')
ra = corp(FLX, 'RestaureazaAmanat')
verifica('Sabloane.Recunoaste(mCale, True)' in ra and 'CStr(e(A_SABLON))' in ra and 'ReseteazaIntercompany' in ra
         and 'mTichetSysId = CStr(e(A_SYSID))' in ra,
         'v4.05: tichetul amanat isi recapata tichetul, sys_id-ul, facturile si acelasi formular inainte de pasii lui')
fdm = corp(sursa('Ep1.bas'), 'FacturaDinMail')
verifica('If oSinguraData Then Exit Do' in fdm and fdm.index('If oSinguraData Then Exit Do') < fdm.index('If Now >= limita Then Exit Do')
         and 'If Len(FacturaDinMail) = 0 And Not oSinguraData Then' in fdm and 'If pana > 0 Then limita = pana' in fdm,
         'v4.05: FACTURA_MAIL o singura data: fara asteptare si fara eroare; limita tichetului amanat')
verifica('fso.CopyFile tmp & "\\campuri.txt", cale & "." & Tichete.OCR_PREGATIT, True' in corp(BIN, 'CampuriCererePdf'),
         'v4.05: OCR-ul reusit ramane langa PDF (recunoasterea tichetului amanat nu-l mai face)')

print('test_siguranta_tichete: %d verificari OK, %d gresite' % (ok, len(rele)))
for x in rele:
    print('  GRESIT:', x)
sys.exit(1 if rele else 0)
