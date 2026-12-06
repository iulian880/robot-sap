"""PT, comanda blocata de Approval Framework (v4.09, AFC0008280 din 02.12.2026). Dupa ALT+S B (salvare + facturare),
fereastra Approval Framework: Notification nu se inchidea cu ENTER, apoi a venit in fata SAP Logon si robotul s-a
oprit. Utilizatorul: TAB ENTER inchide fereastra; VF01 ramane pe Create Billing Document (No billing documents were
generated); Ctrl+A Ctrl+C copiaza comanda; la tichet: Sales Order Numbers = comanda, comentariul
"<comanda> please unblock order / contact responsible person to unblock order, thank you!", Request Info, tichetul urmator.
v4.10 (utilizatorul, 02.12.2026): in loc de Request Info, butonul Mark as Awaiting Info.
  - reguli pure (LibreOffice): InterpretorLogica.TasteApprovalFramework / EsteTitluSapLogon / EcranDupaApproval,
    BrowserLogica.CampSalesOrder / TextComentariuUnblock / CorpComandaBlocata, RezultateLogica.MesajComandaBlocata;
  - legaturile din Flux, Tichete si Setari (cer Excel si Windows) se verifica static.
Scripturile din pagina (Mark as Awaiting Info, campurile sales order) le testeaza tools/js/test_scripturi.js.
    python3 tools/test_comanda_blocata.py
"""
import os, re, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(os.path.dirname(AICI), 'vba')
SCR = tempfile.mkdtemp(prefix='test_comanda_blocata_')
OUT = os.path.join(SCR, 'out.txt')

COMENT = 'please unblock order / contact responsible person to unblock order, thank you!'

TASTE = [(1, 'TAB ENTER'), (0, 'TAB ENTER'), (2, 'ENTER'), (3, 'ENTER')]
LOGON = [('SAP Logon 800', True), (' sap logon 770 ', True), ('SAP Logon Pad 750', True),
         ('PPT(1)/011 Create Billing Document', False), ('SAP Easy Access', False), ('', False)]
ECRAN = [('PPT(1)/011 Create Billing Document', 'BLOCAT'), ('PPT(1)/011 Overview of Billing Items', 'FACTURARE'),
         ('PPT(1)/011 Create Debt memo revenue OH: Item Data', ''), ('SAP Logon 800', ''), ('', '')]
CAMPURI = [('sales_order_numbers,u_sales_order_reason', 'sales_order_numbers'),
           ('u_sales_order_reason,u_sales_order_numbers', 'u_sales_order_numbers'),
           ('u_salesorder', 'u_salesorder'),
           ('invoice_numbers,credit_note_numbers', ''),
           ('', ''),
           ('sales_order"x,sales_order_numbers', 'sales_order_numbers')]
COMENTARII = [('', '70180679', '70180679 ' + COMENT),
              ('{COMANDA} ' + COMENT, ' 70180679 ', '70180679 ' + COMENT),
              ('Order {COMANDA}: please unblock', '70180679', 'Order 70180679: please unblock'),
              ('please unblock', '70180679', '70180679 please unblock')]

linii = ['Sub Main', '    Dim f As Integer', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT)]
for n, _ in TASTE:
    linii.append('    Print #f, "T" & Chr(9) & InterpretorLogica.TasteApprovalFramework(%d)' % n)
for t, _ in LOGON:
    linii.append('    Print #f, "L" & Chr(9) & CStr(InterpretorLogica.EsteTitluSapLogon(%s))' % vb(t))
for t, _ in ECRAN:
    linii.append('    Print #f, "E" & Chr(9) & InterpretorLogica.EcranDupaApproval(%s)' % vb(t))
for c, _ in CAMPURI:
    linii.append('    Print #f, "C" & Chr(9) & BrowserLogica.CampSalesOrder(%s)' % vb(c))
for s, nr, _ in COMENTARII:
    linii.append('    Print #f, "K" & Chr(9) & BrowserLogica.TextComentariuUnblock(%s, %s)' % (vb(s), vb(nr)))
linii += [
    '    Print #f, "J" & Chr(9) & BrowserLogica.CorpComandaBlocata("sales_order_numbers", " 70180679 ", "70180679 please unblock " & Chr(34) & "x" & Chr(34))',
    '    Print #f, "J" & Chr(9) & BrowserLogica.CorpComandaBlocata("x" & Chr(34) & ":1", "70180679", "y")',
    '    Print #f, "M" & Chr(9) & RezultateLogica.MesajComandaBlocata("70180679", "AFC0000001", "100001", True, "")',
    '    Print #f, "M" & Chr(9) & RezultateLogica.MesajComandaBlocata("70180679", "AFC0000001", "", False, "butonul Mark as Awaiting Info")',
    '    Print #f, "M" & Chr(9) & RezultateLogica.MesajComandaBlocata("", "AFC0000001", "100001", False, "nu am citit numarul comenzii")',
    '    Print #f, "M" & Chr(9) & RezultateLogica.MesajComandaBlocata("70180679", "", "100001", False, "")',
    '    Print #f, "S" & Chr(9) & BrowserLogica.STARE_AWAITING_INFO & Chr(9) & BrowserLogica.COMENTARIU_UNBLOCK_IMPLICIT',
    '    Close #f', 'End Sub']

instaleaza({'InterpretorLogica': os.path.join(VBA, 'InterpretorLogica.bas'),
            'RezultateLogica': os.path.join(VBA, 'RezultateLogica.bas'),
            'BrowserLogica': os.path.join(VBA, 'BrowserLogica.bas')},
           {'TestComandaBlocata': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestComandaBlocata.Main')
finally:
    curata(['InterpretorLogica', 'RezultateLogica', 'BrowserLogica', 'TestComandaBlocata'])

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


def lista(prefix):
    return [l.split('\t', 1)[1] if '\t' in l else '' for l in rez if l.split('\t', 1)[0] == prefix]


for nume, cazuri, prefix in [('TasteApprovalFramework', TASTE, 'T'), ('EsteTitluSapLogon', LOGON, 'L'),
                             ('EcranDupaApproval', ECRAN, 'E'), ('CampSalesOrder', CAMPURI, 'C')]:
    got = lista(prefix)
    verifica(len(got) == len(cazuri), '%s: %d rezultate din %d' % (nume, len(got), len(cazuri)))
    for (arg, astept), g in zip(cazuri, got):
        verifica(g == str(astept), '%s(%r) = %r, trebuie %r' % (nume, arg, g, str(astept)))
got = lista('K')
verifica(len(got) == len(COMENTARII), 'TextComentariuUnblock: %d rezultate' % len(got))
for (s, nr, astept), g in zip(COMENTARII, got):
    verifica(g == astept, 'TextComentariuUnblock(%r, %r) = %r, trebuie %r' % (s, nr, g, astept))
j = lista('J')
verifica(j[:1] == ['{"sales_order_numbers":"70180679","comments":"70180679 please unblock \\"x\\""}'],
         'CorpComandaBlocata: JSON cu campul, numarul fara spatii si comentariul escapat: %r' % j[:1])
verifica(j[1:2] == [''], 'CorpComandaBlocata: camp nesigur -> "" (nimic nu intra in JSON): %r' % j[1:2])
m = lista('M')
verifica(len(m) == 4, 'MesajComandaBlocata: %d rezultate' % len(m))
if len(m) == 4:
    verifica(m[0] == 'Clientul 100001 necesita aprobare: tichetul AFC0000001 -> comanda 70180679 (blocata - Approval Framework). '
                    'Nefacturat; tichetul e pe Awaiting Info, cu Sales Order Numbers si comentariul pentru deblocare.',
             'MesajComandaBlocata reusit: %r' % m[0])
    verifica(m[1].startswith('Comanda necesita aprobare: tichetul AFC0000001 -> comanda 70180679') and
             'tichetul NU e pe Awaiting Info (butonul Mark as Awaiting Info): fa-o de mana (Sales Order Numbers, comentariul, Mark as Awaiting Info).' in m[1],
             'MesajComandaBlocata nereusit: %r' % m[1])
    verifica('comanda (numarul il vezi in SAP)' in m[2] and '(nu am citit numarul comenzii)' in m[2], 'fara numar: %r' % m[2])
    verifica(m[3] == 'Clientul 100001 necesita aprobare: comanda 70180679 (blocata - Approval Framework). Nefacturat.',
             'fara tichet: %r' % m[3])
s = lista('S')
verifica(s == ['18\t{COMANDA} ' + COMENT], 'STARE_AWAITING_INFO = 18 si comentariul implicit al utilizatorului: %r' % s)


# --- legaturile (static) ---
def sursa(nume):
    return open(os.path.join(VBA, nume), encoding='latin-1').read()


def corp(text, procedura):
    m = re.search(r'^(?:Public |Private )?(Sub|Function) %s\b.*?^End (Sub|Function)' % re.escape(procedura), text,
                  re.M | re.S | re.I)
    return m.group(0) if m else ''


FLX = sursa('Flux.bas')
tr = corp(FLX, 'TreciDeApprovalFramework')
verifica('taste = InterpretorLogica.TasteApprovalFramework(peAceeasi)' in tr and 'Tastatura.ApasaTaste taste, h' in tr
         and 'Tastatura.ApasaTaste "ENTER", h' not in tr,
         'Flux: Approval Framework primeste TAB ENTER, apoi ENTER (nu ENTER din prima)')
verifica('hNou = AsteaptaSapDupaApproval(pas)' in tr and 'If hNou <> h Then' in tr and 'peAceeasi = 0' in tr,
         'Flux: dupa inchidere asteapta VF01 (SAP Logon trecut deoparte); aceeasi fereastra adusa iar in fata nu mai primeste TAB')
asp = corp(FLX, 'AsteaptaSapDupaApproval')
verifica('InterpretorLogica.EsteTitluSapLogon(titlu)' in asp and 'AduSapInapoiDupaLogon' in asp
         and asp.index('EsteTitluSapLogon') < asp.index('ClaseFereastra("POPUP")'),
         'Flux: SAP Logon (clasa de popup) e recunoscut inaintea popup-urilor si fereastra SAP e adusa inapoi')
verifica('InterpretorLogica.EcranDupaApproval(titlu)' in asp and 'ClepsidraPeFereastra(f)' in asp and '>= 1' in asp
         and '> 60' in asp, 'Flux: ecranul VF01 conteaza doar asezat (1 s, fara clepsidra); cel mult 60 s')
verifica('SapNavigare.ActiveazaSapCuPopup' in corp(FLX, 'AduSapInapoiDupaLogon')
         and 'On Error Resume Next' in corp(FLX, 'AduSapInapoiDupaLogon'), 'Flux: aducerea SAP inapoi nu opreste robotul')
ta = corp(FLX, 'TrateazaApprovalFramework')
verifica('blocat = (ecran = InterpretorLogica.DUPA_APPROVAL_BLOCAT)' in ta and 'nrComanda = CitesteComandaDinVf01(hSap, pas)' in ta
         and 'If Len(nrComanda) = 0 Then nrComanda = CitesteComandaDinVa03(hSap, pas)' in ta,
         'Flux: comanda blocata -> numarul din VF01, altfel (sau necitit) din /nVA03')
verifica(ta.index('IntoarceLaEasyAccessDupaUnblock pas') < ta.index('CereInfoTichetSigur(nrComanda, detaliu, pas)')
         and 'ElseIf blocat Then' in ta and 'RezultateLogica.MesajComandaBlocata(nrComanda, mTichet, mClientCurent, tichetOk, detaliu)' in ta,
         'Flux: tichetul se atinge dupa ce SAP e inapoi la Easy Access, doar la comanda blocata si fara comanda altui tichet')
verifica('mMesajUnblock = mesaj' in ta, 'Flux: tichetul iese din pasi si lista trece la urmatorul (mMesajUnblock)')
vf = corp(FLX, 'CitesteComandaDinVf01')
verifica('Tastatura.ApasaTaste "CTRL+A CTRL+C", h' in vf and 'GolesteClipboardSigur' in vf
         and 'Len(nr) >= 6' in vf and 'Not (nr Like "*[!0-9]*")' in vf,
         'Flux: VF01 -> Ctrl+A Ctrl+C pe comanda, clipboard golit inainte, doar un numar intreg (nu o data)')
ci = corp(FLX, 'CereInfoTichetSigur')
verifica('If mDryRun Then' in ci and ci.index('If mDryRun Then') < ci.index('Tichete.CereInfoComandaBlocata'),
         'Flux: in Test nu se scrie nimic pe tichet')
verifica('Setari.CfgOptional("UnblockComentariu", BrowserLogica.COMENTARIU_UNBLOCK_IMPLICIT)' in ci
         and 'BrowserLogica.TextComentariuUnblock' in ci, 'Flux: comentariul din Config UnblockComentariu, cu {COMANDA}')
verifica('ConfirmaTichet' in ci and 'Resume Final' in ci and 'Err.Raise' not in ci and 'mSapActivat = False' in ci,
         'Flux: Mark as Awaiting Info respecta ConfirmaTichet, nu opreste lista la o eroare si aduce SAP inapoi')
TIC = sursa('Tichete.bas')
cb = corp(TIC, 'CereInfoComandaBlocata')
verifica('BrowserLogica.ScriptCampuriSalesOrder' in cb and 'BrowserLogica.CampSalesOrder' in cb
         and 'BrowserLogica.CorpComandaBlocata(camp, comanda, comentariu)' in cb and 'AceleasiFacturi' in cb,
         'Tichete: Sales Order Numbers gasit dupa nume, scris o singura data, cu comentariul')
verifica(cb.index('ScriptActualizeaza') < cb.index('ArataTichet sysId') < cb.index('ScriptMarkAwaitingInfo(numar, comentariu)')
         and 'BrowserLogica.STARE_AWAITING_INFO' in cb and '> 30' in cb,
         'Tichete: intai numarul si comentariul, apoi Mark as Awaiting Info in pagina, apoi State = 18 (cel mult 30 s)')
SET = sursa('Setari.bas')
mset = re.search(r'K l, S_TICHETE, "UnblockComentariu", "([^"]*)", "TEXT"', SET)
verifica(bool(mset) and mset.group(1) == '{COMANDA} ' + COMENT,
         'Setari: Config UnblockComentariu cu textul implicit al utilizatorului (acelasi ca in BrowserLogica)')

BL = sursa('BrowserLogica.bas')
sm = corp(BL, 'ScriptMarkAwaitingInfo')
verifica("buton(document,'Mark as Awaiting Info')" in sm and "buton(document,'Request Info')" not in sm,
         'v4.10: in pagina se apasa Mark as Awaiting Info, nu Request Info')

print('test_comanda_blocata: %d verificari OK, %d gresite' % (ok, len(rele)))
for x in rele:
    print('  GRESIT:', x)
sys.exit(1 if rele else 0)
