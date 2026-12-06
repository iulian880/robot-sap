"""Testul pentru RezultateLogica.bas: rezumatul pe fisier din foaia Rezultate, cu tichetul si numerele
facturilor langa numele fisierului (v3.35). Date anonimizate. Ruleaza modulul in LibreOffice.
    python3 tools/test_rezultate.py
"""
import os, sys, tempfile
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_rezultate_')
OUT = os.path.join(SCR, 'out.txt')

# Ora | Sistem | Fisier | Tip | Numar / mesaj  (ordinea in care le scrie robotul)
RANDURI = [
    ('2026-11-18 10:00:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'TICHET', 'AFC0000001'),
    ('2026-11-18 10:05:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'COMANDA', '1001'),
    ('2026-11-18 10:05:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'COMANDA', '1002'),
    ('2026-11-18 10:09:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'FACTURA', 'F02'),
    ('2026-11-18 10:09:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'FACTURA', 'F01'),
    ('2026-11-18 11:00:00', 'POE', r'C:\D\EBU1_POE.xlsx', 'DE VERIFICAT', 'Pas 14: oprit'),
    ('2026-11-18 11:30:00', 'POE', r'C:\D\EBU1_POE.xlsx', 'COMANDA', '2001'),
    ('2026-11-18 11:40:00', 'POE', r'C:\D\EBU1_POE.xlsx', 'FACTURA', 'F10'),
    ('2026-11-17 09:00:00', 'PT', r'C:\D\Fara_tichet.xlsx', 'COMANDA', '3001'),
    ('2026-11-18 12:00:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'TICHET', 'AFC0000002'),
    ('2026-11-18 12:05:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'COMANDA', '1003'),
    ('2026-11-18 12:06:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'DE VERIFICAT', 'Pas 30: oprit'),
    ('2026-11-17 08:00:00', 'POE', r'C:\D\Inchis.xlsx', 'TICHET', 'AFC0000003'),
    ('2026-11-17 08:30:00', 'POE', r'C:\D\Inchis.xlsx', 'FACTURA', 'F20'),
    ('2026-11-17 08:31:00', 'POE', r'C:\D\Inchis.xlsx', 'TICHET INCHIS', 'AFC0000003'),
    ('2026-11-18 12:07:00', 'S4', r'C:\D\UK_Template_S4.xlsx', 'DE VERIFICAT', 'Pas 31: oprit'),
]

linii = ['Sub Main', '    Dim f As Integer, v As Variant, rez As Variant, i As Long, j As Long, s As String',
         '    Dim w As Variant, x As Variant, acum As Date',
         '    ReDim v(1 To %d, 1 To 5)' % len(RANDURI)]
for i, (ora, sis, fis, tip, nr) in enumerate(RANDURI, 1):
    d, h = ora.split(' ')
    y, mo, z = (int(x) for x in d.split('-'))
    hh, mi, ss = (int(x) for x in h.split(':'))
    linii.append('    v(%d, 1) = DateSerial(%d, %d, %d) + TimeSerial(%d, %d, %d)' % (i, y, mo, z, hh, mi, ss))
    linii.append('    v(%d, 2) = %s: v(%d, 3) = %s: v(%d, 4) = %s: v(%d, 5) = %s'
                 % (i, vb(sis), i, vb(fis), i, vb(tip), i, vb(nr)))
linii += ['    f = FreeFile', '    Open %s For Output As #f' % vb(OUT),
          '    rez = RezultateLogica.RezumatPeFisier(v, 25)',
          '    For i = 1 To UBound(rez, 1)', '        s = ""',
          '        For j = 1 To 7', '            s = s & IIf(j > 1, Chr(9), "") & CStr(rez(i, j))', '        Next j',
          '        Print #f, "R" & Chr(9) & s & Chr(9) & Format(rez(i, 8), "dd.mm.yyyy hh:mm")', '    Next i',
          '    x = RezultateLogica.RanduriRezumat(rez, DateSerial(2026, 11, 18))',
          '    Print #f, "FOAIE" & Chr(9) & UBound(x, 1) & Chr(9) & x(3, 1) & Chr(9) & x(3, 3) & Chr(9) & x(4, 1) & Chr(9) & x(4, 3) & Chr(9) & x(5, 2)',
          '    Print #f, "GOL" & Chr(9) & CStr(IsEmpty(RezultateLogica.RezumatPeFisier(Empty, 25)))',
          '    s = RezultateLogica.UltimulFisier(v)', '    Print #f, "ULTIM" & Chr(9) & s',
          '    rez = RezultateLogica.StareContinuare(v, "c:\\d\\uk_template_s4.xlsx")',
          '    Print #f, "S4" & Chr(9) & rez(0) & Chr(9) & Replace(rez(1), vbCrLf, ",") & Chr(9) & Replace(rez(2), vbCrLf, ",")',
          '    rez = RezultateLogica.StareContinuare(v, "C:\\D\\Fara_tichet.xlsx")',
          '    Print #f, "FT" & Chr(9) & rez(0) & Chr(9) & Replace(rez(1), vbCrLf, ",") & Chr(9) & Replace(rez(2), vbCrLf, ",")',
          '    rez = RezultateLogica.StareContinuare(v, "C:\\D\\Inchis.xlsx")',
          '    Print #f, "IN" & Chr(9) & rez(0) & Chr(9) & Replace(rez(1), vbCrLf, ",") & Chr(9) & Replace(rez(2), vbCrLf, ",")',
          '    rez = RezultateLogica.StareContinuare(Empty, "x")',
          '    Print #f, "GOL2" & Chr(9) & rez(0) & rez(1) & rez(2) & Chr(9) & UBound(rez)',
          '    ReDim x(1 To 5, 1 To 5)',
          '    x(1, 3) = "C:\\D\\Doua.xlsx": x(1, 4) = "COMANDA": x(1, 5) = "4001"',
          '    x(2, 3) = "C:\\D\\Doua.xlsx": x(2, 4) = "FACTURA": x(2, 5) = "F41"',
          '    x(3, 3) = "C:\\D\\Alt.xlsx": x(3, 4) = "COMANDA": x(3, 5) = "5001"',
          '    x(4, 3) = "C:\\D\\Doua.xlsx": x(4, 4) = "COMANDA": x(4, 5) = "4002"',
          '    x(5, 3) = "C:\\D\\Doua.xlsx": x(5, 4) = "FACTURA": x(5, 5) = "F42"',
          '    rez = RezultateLogica.StareContinuare(x, "C:\\D\\Doua.xlsx")',
          '    Print #f, "R2" & Chr(9) & rez(0) & Chr(9) & Replace(rez(1), vbCrLf, ",") & Chr(9) & Replace(rez(2), vbCrLf, ",")',
          '    acum = DateSerial(2026, 11, 18) + TimeSerial(13, 0, 0)',
          '    rez = RezultateLogica.RezumatPeFisier(v, 1, "C:\\D\\Inchis.xlsx", "AFC0000003")',
          '    Print #f, "TI" & Chr(9) & CStr(rez(1, 9)) & Chr(9) & rez(1, 6)',
          '    rez = RezultateLogica.RezumatPeFisier(v, 1, "C:\\D\\Inchis.xlsx", "AFC_NOU")',
          '    Print #f, "FRESH" & Chr(9) & CStr(IsEmpty(rez))',
          '    ReDim w(1 To %d, 1 To 5)' % (len(RANDURI) + 3),
          '    For i = 1 To %d: For j = 1 To 5: w(i, j) = v(i, j): Next j: Next i' % len(RANDURI),
          '    w(%d, 1) = DateSerial(2026, 11, 18) + TimeSerial(12, 30, 0): w(%d, 2) = "POE": w(%d, 3) = "C:\\D\\Inchis.xlsx": '
          'w(%d, 4) = "TICHET": w(%d, 5) = "AFC0000004"' % ((len(RANDURI) + 1,) * 5),
          '    w(%d, 1) = "18.11.2026 10:00": w(%d, 2) = "S4": w(%d, 3) = "C:\\D\\Text.xlsx": w(%d, 4) = "DE VERIFICAT": '
          'w(%d, 5) = "ora ca text"' % ((len(RANDURI) + 2,) * 5),
          '    w(%d, 1) = "ieri": w(%d, 2) = "S4": w(%d, 3) = "C:\\D\\Text.xlsx": w(%d, 4) = "DE VERIFICAT": '
          'w(%d, 5) = "fara data"' % ((len(RANDURI) + 3,) * 5),
          '    rez = RezultateLogica.RezumatPeFisier(w, 1, "", "AFC0000004")',
          '    Print #f, "TN" & Chr(9) & CStr(rez(1, 9)) & Chr(9) & rez(1, 6)',
          '    Print #f, "DV" & Chr(9) & RezultateLogica.DeVerificatRecente(v, 7, acum) & Chr(9) & '
          'RezultateLogica.DeVerificatRecente(v, 7, DateSerial(2026, 11, 30)) & Chr(9) & '
          'RezultateLogica.DeVerificatRecente(Empty, 7, acum)',
          '    Print #f, "DVT" & Chr(9) & RezultateLogica.DeVerificatRecente(w, 7, acum)',
          '    Print #f, "MS" & Chr(9) & RezultateLogica.MomentScurt(DateSerial(2026, 11, 18) + TimeSerial(12, 7, 0), acum) & Chr(9) & '
          'RezultateLogica.MomentScurt(DateSerial(2026, 11, 17) + TimeSerial(9, 0, 0), acum) & Chr(9) & '
          'RezultateLogica.MomentScurt(DateSerial(2026, 11, 10) + TimeSerial(8, 0, 0), acum) & Chr(9) & "[" & '
          'RezultateLogica.MomentScurt("", acum) & RezultateLogica.MomentScurt(Empty, acum) & "]"',
          '    Print #f, "MST" & Chr(9) & RezultateLogica.MomentScurt("18.11.2026 12:07", acum) & Chr(9) & "[" & '
          'RezultateLogica.MomentScurt("abc", acum) & "]"',
          '    Print #f, "FR" & Chr(9) & Replace(RezultateLogica.FacturiPeRanduri("F02, F01"), Chr(13) & Chr(10), "|") & Chr(9) & '
          '"[" & RezultateLogica.FacturiPeRanduri(" F10 ") & "]" & Chr(9) & "[" & RezultateLogica.FacturiPeRanduri("") & "]" & '
          'Chr(9) & Replace(RezultateLogica.FacturiPeRanduri("a,,b"), Chr(13) & Chr(10), "|")',
          '    rez = RezultateLogica.ContoareAzi(w, acum)',
          '    Print #f, "CA" & Chr(9) & rez(0) & "|" & rez(1) & "|" & rez(2)',
          '    rez = RezultateLogica.ContoareAzi(Empty, acum)',
          '    Print #f, "CA0" & Chr(9) & rez(0) & "|" & rez(1) & "|" & rez(2)',
          '    Print #f, "LINII" & Chr(9) & Replace(RezultateLogica.FacturiPeRanduri(" 0001" & Chr(10) & "0002" & Chr(13) & Chr(10) & "0003"), Chr(13) & Chr(10), "|")',
          '    ReDim x(1 To 3, 1 To 6)',
          '    For i = 1 To 3: x(i, 3) = "Form.xlsx": Next i',
          '    x(1, 4) = "TICHET": x(1, 5) = "AFC1": x(1, 6) = "AFC1"',
          '    x(2, 4) = "DE VERIFICAT": x(2, 6) = "AFC1"',
          '    Print #f, "STOP" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1"))',
          '    x(2, 2) = "EP1": x(2, 4) = "FACTURA": x(2, 5) = "creat in SAP (EP1)"',
          '    Print #f, "POST" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1"))',
          '    rez = RezultateLogica.StareContinuare(x, "Form.xlsx")',
          '    Print #f, "REIA_EP1" & Chr(9) & rez(0) & Chr(9) & rez(2)',
          '    x(2, 5) = "00001111"',
          '    Print #f, "FACTURA_EP1" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1"))',
          '    x(2, 2) = "PT": x(2, 4) = "COMANDA": x(2, 5) = "creat in SAP (PT)"',
          '    Print #f, "SALVARE_PT" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1"))',
          '    x(2, 4) = RezultateLogica.COMANDA_CONFIRMATA: x(2, 5) = "Ecranul de facturare"',
          '    Print #f, "COMANDA_PT" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1"))',
          '    ReDim x(1 To 3, 1 To 5)',
          '    For i = 1 To 3: x(i, 2) = "S4": x(i, 3) = "Form.xlsx": Next i',
          '    x(1, 4) = "TICHET": x(1, 5) = "AFC1"',
          '    x(2, 4) = "TICHET": x(2, 5) = "AFC2"',
          '    x(3, 4) = "COMANDA": x(3, 5) = "00123"',
          '    Print #f, "ISTORIC" & Chr(9) & CStr(RezultateLogica.TichetProcesat(x, "AFC1")) & "|" & CStr(RezultateLogica.TichetProcesat(x, "afc2"))',
          '    ReDim x(1 To 8, 1 To 6)',
          '    For i = 1 To 8: x(i, 3) = "Form.xlsx": Next i',
          '    x(1, 4) = "TICHET": x(1, 5) = "AFC1": x(1, 6) = "AFC1"',
          '    x(2, 4) = "FACTURA": x(2, 5) = "0001": x(2, 6) = "AFC1"',
          '    x(3, 4) = "COMANDA": x(3, 5) = "C2": x(3, 6) = "AFC1"',
          '    rez = RezultateLogica.StareContinuare(x, "Form.xlsx")',
          '    Print #f, "MIX" & Chr(9) & rez(0) & Chr(9) & rez(1) & Chr(9) & rez(2)',
          '    x(4, 4) = "TICHET INCHIS": x(4, 5) = "AFC1": x(4, 6) = "AFC1"',
          '    x(5, 4) = "DE VERIFICAT": x(5, 6) = "AFC1"',
          '    x(6, 4) = "FACTURA": x(6, 5) = "0002": x(6, 6) = "Fara tichet"',
          '    rez = RezultateLogica.StareContinuare(x, "Form.xlsx")',
          '    Print #f, "MANUAL" & Chr(9) & rez(0) & Chr(9) & rez(1) & Chr(9) & rez(2)',
          '    x(7, 4) = "TICHET": x(7, 5) = "AFC1": x(7, 6) = "AFC1"',
          '    x(8, 4) = "FACTURA": x(8, 5) = "0003": x(8, 6) = "AFC1"',
          '    rez = RezultateLogica.RezumatPeFisier(x, 1, "", "AFC1")',
          '    Print #f, "REOPEN" & Chr(9) & rez(1, 3) & Chr(9) & rez(1, 7) & Chr(9) & CStr(rez(1, 9))',
          '    Print #f, "BADDATE" & Chr(9) & "[" & RezultateLogica.MomentScurt("999999999999.01.2026", acum) & '
          'RezultateLogica.MomentScurt("31.02.2026", acum) & RezultateLogica.MomentScurt("01.01.2026 25:65", acum) & "]"',
          # v3.77: Approval Framework (client, tichet -> comanda), randul OPRIT si raportul listei
          '    Print #f, "AP1" & Chr(9) & RezultateLogica.MesajDoarComandaUnblock("70180001", "AFC0000002", "100001")',
          '    Print #f, "AP2" & Chr(9) & RezultateLogica.MesajDoarComandaUnblock("", "AFC0000002", "")',
          '    Print #f, "LA" & Chr(9) & RezultateLogica.LinieAprobare("AFC0000002", "70180001", "100001") & Chr(9) & '
          'RezultateLogica.LinieAprobare("", "", "")',
          '    ReDim x(1 To 4, 1 To 6)',
          '    x(1, 4) = "COMANDA": x(1, 5) = "70180001": x(1, 6) = "AFC0000001"',
          '    x(2, 4) = "FACTURA": x(2, 5) = "70180002": x(2, 6) = "AFC0000005"',
          '    x(3, 4) = "COMANDA": x(3, 5) = "70180003": x(3, 6) = "AFC0000002"',
          '    x(4, 4) = "COMANDA": x(4, 5) = "70180004": x(4, 6) = "Fara tichet"',
          '    Print #f, "TC" & Chr(9) & RezultateLogica.TichetCuComanda(x, "70180001", "AFC0000002") & Chr(9) & '
          'RezultateLogica.TichetCuComanda(x, " 70180003 ", "afc0000002") & "|" & RezultateLogica.TichetCuComanda(x, "70180002", "AFC0000002") & '
          '"|" & RezultateLogica.TichetCuComanda(x, "70180004", "AFC0000002") & "|" & RezultateLogica.TichetCuComanda(x, "", "AFC0000002") & '
          '"|" & RezultateLogica.TichetCuComanda(Empty, "70180001", "AFC0000002")',
          # v3.79 (C1): factura / comanda citita din SAP care e deja a altui tichet
          '    Print #f, "TD" & Chr(9) & RezultateLogica.TichetCuDocument(x, "FACTURA", "70180002", "AFC0000002") & Chr(9) & '
          'RezultateLogica.TichetCuDocument(x, "factura", " 70180002 ", "afc0000005") & "|" & '
          'RezultateLogica.TichetCuDocument(x, "COMANDA", "70180002", "AFC0000002") & "|" & '
          'RezultateLogica.TichetCuDocument(x, "FACTURA", "70180004", "AFC0000002") & "|" & '
          'RezultateLogica.TichetCuDocument(x, "", "70180001", "AFC0000002") & "|" & RezultateLogica.TichetCuDocument(Empty, "FACTURA", "70180002", "")',
          '    Print #f, "MD" & Chr(9) & RezultateLogica.MesajDocumentAltTichet("FACTURA", "70180002", "AFC0000005", "AFC0000006")',
          '    Print #f, "TS" & Chr(9) & Replace(RezultateLogica.TextScurtPentruMesaj("Raport scurt", "C:\\x\\r.txt"), Chr(13) & Chr(10), "/")',
          '    Print #f, "TL" & Chr(9) & Len(RezultateLogica.TextScurtPentruMesaj(String(2000, "a"), "C:\\r.txt")) & Chr(9) & '
          'Right(Replace(RezultateLogica.TextScurtPentruMesaj(String(2000, "a"), "C:\\r.txt"), Chr(13) & Chr(10), "/"), 130)',
          '    Print #f, "RO" & Chr(9) & RezultateLogica.RezumatOprire("Pas 83", "Oprit de utilizator" & Chr(13) & Chr(10) & "(mouse)", '
          '"Awaiting Info", "70180001" & Chr(13) & Chr(10) & "70180002", "", ";COMANDA;FACTURA;", "100001")',
          '    Print #f, "RO0" & Chr(9) & RezultateLogica.RezumatOprire("Pas 2", String(400, "x"), "", "", "", "", "")',
          '    Print #f, "RL" & Chr(9) & Replace(RezultateLogica.TextRaportLista(4, 1, 1, "  - AFC0000003: lipsa PO", '
          '"  - AFC0000002 -> comanda 70180001 (client 100001)"), Chr(13) & Chr(10), "/")',
          '    Print #f, "RL0" & Chr(9) & Replace(RezultateLogica.TextRaportLista(2, 2, 0, "", ""), Chr(13) & Chr(10), "/")',
          # v3.78: aprobarea ServiceNow are partea ei in raport si in mesajul de la sfarsit
          '    Print #f, "LSN" & Chr(9) & RezultateLogica.LinieAprobareSN(" AFC0000004 ", "trimis la aprobare (TST1ABC)")',
          '    Print #f, "RLSN" & Chr(9) & Replace(RezultateLogica.TextRaportLista(5, 1, 0, "", '
          '"  - AFC0000002 -> comanda 70180001 (client 100001)" & Chr(13) & Chr(10) & "  - " & '
          'RezultateLogica.LinieAprobareSN("AFC0000004", "trimis la aprobare (TST1ABC)")), Chr(13) & Chr(10), "/")',
          '    Print #f, "AS1" & Chr(9) & Replace(RezultateLogica.TextAprobareSingur("  - " & '
          'RezultateLogica.LinieAprobareSN("AFC0000004", "in asteptarea aprobarii")), Chr(13) & Chr(10), "/")',
          '    Print #f, "AS2" & Chr(9) & Replace(RezultateLogica.TextAprobareSingur("  - AFC0000002 -> comanda 70180001"), '
          'Chr(13) & Chr(10), "/")',
          '    ReDim x(1 To 9000, 1 To 5)',
          '    For i = 1 To 3000',
          '        j = i * 3 - 2',
          '        x(j, 3) = "Form.xlsx": x(j, 4) = "TICHET": x(j, 5) = "AFC" & i',
          '        x(j+1, 3) = "form.xlsx": x(j+1, 4) = "FACTURA": x(j+1, 5) = "00" & i',
          '        x(j+2, 3) = "Form.xlsx": x(j+2, 4) = "TICHET INCHIS": x(j+2, 5) = "AFC" & i',
          '    Next i',
          '    rez = RezultateLogica.RezumatPeFisier(x, 25)',
          '    For i = 1 To UBound(rez, 1)',
          '        Print #f, "STRESS" & Chr(9) & rez(i, 2) & Chr(9) & rez(i, 3) & Chr(9) & rez(i, 6)',
          '    Next i',
          '    Close #f', 'End Sub']

instaleaza({'RezultateLogica': os.path.join(AICI, '..', 'vba', 'RezultateLogica.bas')},
           {'TestRezultate': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestRezultate.Main')
finally:
    curata(['RezultateLogica', 'TestRezultate'])

if not os.path.exists(OUT):
    print('NU A RULAT (modulul lipseste sau nu compileaza)', r.stdout[-800:], r.stderr[-800:])
    print('1 TESTE AU ESUAT')
    sys.exit(1)
rez = [l.split('\t') for l in open(OUT, encoding='utf-8', errors='replace').read().splitlines()]
randuri = [l[1:] for l in rez if l[0] == 'R']
gol = [l[1] for l in rez if l[0] == 'GOL']
alte = {l[0]: l[1:] for l in rez if l[0] not in ('R', 'STRESS', 'GOL')}
verificari = [
    ('facturile tichetului ocupa randuri consecutive in foaie',
     alte.get('FOAIE') == ['6', 'AFC0000001', 'F02', '', 'F01', 'Fara_tichet.xlsx']),
    ('tichet oprit inainte de salvare sau EP1 postat fara numar: neprocesat', alte.get('STOP') == alte.get('POST') == ['False']),
    ('la reluare, o postare EP1 fara numar nu este tratata ca factura', alte.get('REIA_EP1') == ['AFC1', '']),
    ('numar de factura EP1: procesat', alte.get('FACTURA_EP1') == ['True']),
    ('PT: trimiterea tastei de salvare si confirmarea SAP au efecte diferite',
     alte.get('SALVARE_PT') == ['False'] and alte.get('COMANDA_PT') == ['True']),
    ('istoric fara coloana Tichet: comanda din SAP apartine tichetului corect', alte.get('ISTORIC') == ['False|True']),
    ('copierea facturilor din celula multiliniara pastreaza zerourile si ordinea', alte.get('LINII') == ['0001|0002|0003']),
    ('continuare cu comanda dupa factura in acelasi tichet', alte.get('MIX') == ['AFC1', 'C2', '0001']),
    ('continuare manuala dupa un tichet inchis pe aceeasi cale', alte.get('MANUAL') == ['', '', '0002']),
    ('tichet redeschis, cu avertisment dupa inchidere si documente din ambele rulari',
     alte.get('REOPEN') == ['0001, 0003', '1', 'False']),
    ('date imposibile sau prea lungi', alte.get('BADDATE') == ['[]']),
    ('9000 evenimente, 3000 tichete pe aceeasi cale; ultimele 25 izolate',
     [r[1:] for r in rez if r[0] == 'STRESS'] == [[f'AFC{i}', f'00{i}', '1'] for i in range(3000, 2975, -1)]),
    ('primul tichet pastreaza ambele facturi in ordine',
     any(x[1:7] == ['AFC0000001', 'F02, F01', 'S4', '2', '2', '0'] for x in randuri)),
    ('5 grupuri, inclusiv doua tichete cu acelasi formular', [x[0] for x in randuri] == ['UK_Template_S4.xlsx', 'EBU1_POE.xlsx', 'UK_Template_S4.xlsx', 'Fara_tichet.xlsx', 'Inchis.xlsx']),
    ('S4: ultimul tichet si facturile langa fisier, in ordinea din Rezultate',
     randuri[0][:3] == ['UK_Template_S4.xlsx', 'AFC0000002', ''] if randuri else False),
    ('S4: sistem, 1 comanda, 0 facturi, 2 de verificat, ultima rulare 12:07',
     randuri[0][3:] == ['S4', '1', '0', '2', '18.11.2026 12:07'] if randuri else False),
    ('POE: fara tichet in Rezultate -> gol; 1 factura; 1 de verificat',
     randuri[1][1:7] == ['', 'F10', 'POE', '1', '1', '1'] if len(randuri) > 1 else False),
    ('fara facturi -> coloana Facturi goala', randuri[3][1:3] == ['', ''] if len(randuri) > 3 else False),
    ('fara randuri -> Empty', gol == ['True']),
    ('continuare: fisierul ultimei rulari = ultimul rand', alte.get('ULTIM') == [r'C:\D\UK_Template_S4.xlsx']),
    ('continuare S4: ultimul tichet si doar comenzile/facturile de dupa el (fara diferente de litere)',
     alte.get('S4') == ['AFC0000002', '1003', '']),
    ('continuare fara tichet: toate comenzile fisierului', alte.get('FT') == ['', '3001', '']),
    ('continuare fara randuri: 3 texte goale', alte.get('GOL2') == ['', '2']),
    # v3.45: fara tichet, doar ultima rulare a fisierului (altfel VF31 ar procesa din nou facturile vechi)
    ('continuare fara tichet, fisier rulat de doua ori: doar comenzile/facturile ultimei rulari',
     alte.get('R2') == ['', '4002', 'F42']),
    ('continuare: tichet deja inchis -> nu se mai inchide (tichet gol), facturile raman', alte.get('IN') == ['', '', 'F20']),
    ('rezumat: TICHET INCHIS nu schimba tichetul afisat',
     [x[1] for x in randuri if x[0] == 'Inchis.xlsx'] == ['AFC0000003']),
    ('tichet_inchis', alte.get('TI') == ['True', '1'] and alte.get('FRESH') == ['True']),
    ('tichet_inchis_doar_al_lui: tichetul nou dupa cel inchis nu e inchis', alte.get('TN') == ['False', '0']),
    ('de_verificat_recente: 7 zile -> 3; dupa 12 zile -> 0; fara randuri -> 0', alte.get('DV') == ['3', '0', '0']),
    ('de_verificat_recente_text: ora ca text se numara, "ieri" se ignora fara eroare', alte.get('DVT') == ['4']),
    ('moment_scurt: azi / ieri / data; gol -> ""',
     alte.get('MS') == ['azi 12:07', 'ieri 09:00', '10.11.2026 08:00', '[]']),
    ('moment_scurt_text: ora ca text -> azi; text oarecare -> ""', alte.get('MST') == ['azi 12:07', '[]']),
    ('facturi_pe_randuri', alte.get('FR') == ['F02|F01', '[F10]', '[]', 'a|b']),
    # v3.77
    ('aprobare: clientul, tichetul -> comanda, needs unblock, cere aprobarea in tichet',
     alte.get('AP1') == ['Clientul 100001 necesita aprobare: tichetul AFC0000002 -> comanda 70180001 (needs unblock - '
                         'Approval Framework). Nefacturat; tichetul ramane deschis: cere aprobarea in tichet.']),
    ('aprobare fara client si fara numar de comanda',
     (alte.get('AP2') or [''])[0].startswith('Comanda necesita aprobare: tichetul AFC0000002 -> comanda (numarul il vezi in SAP)')),
    ('linia de aprobare din raport', alte.get('LA') == ['AFC0000002 -> comanda 70180001 (client 100001)',
                                                         '(fara tichet) -> comanda (vezi in SAP)']),
    ('comanda citita din VA03 e a altui tichet (doar COMANDA, nu Fara tichet, nu acelasi tichet)',
     alte.get('TC') == ['AFC0000001', '||||']),
    # v3.79 (C1)
    ('document citit din SAP e al altui tichet: doar acelasi tip, nu Fara tichet, nu acelasi tichet, nu gol',
     alte.get('TD') == ['AFC0000005', '||||']),
    ('mesajul de oprire: numarul, tichetul lui si ca nu inchid tichetul',
     alte.get('MD') == ['FACTURA citita din SAP (70180002) e deja in Rezultate la tichetul AFC0000005: SAP a aratat numarul '
                        'altui document, deci factura tichetului AFC0000006 probabil NU s-a creat. Nu inchid tichetul. '
                        'Verifica in SAP ce s-a salvat inainte de orice reluare.']),
    # v3.79 (N7)
    ('raportul scurt ramane intreg, cu calea fisierului', alte.get('TS') == ['Raport scurt//Raportul complet: C:\\x\\r.txt/(Panou > ... > Raportul ultimei liste)']),
    ('raportul lung se scurteaza sub limita ferestrei Windows si trimite la fisier',
     int((alte.get('TL') or ['9999'])[0]) < 1024 and (alte.get('TL') or ['', ''])[1].endswith('Raportul complet: C:\\r.txt/(Panou > ... > Raportul ultimei liste)')
     and '(raportul continua in fisier)' in (alte.get('TL') or ['', ''])[1] or print(alte.get('TL'))),
    ('randul OPRIT: pas, motiv pe un rand, stare, documente, comenzi, facturi, client',
     alte.get('RO') == ['Pas 83: Oprit de utilizator (mouse) | stare tichet: Awaiting Info | documente create: COMANDA, FACTURA | '
                        'comenzi: 70180001, 70180002 | facturi: - | client: 100001']),
    ('randul OPRIT: motivul lung se taie la 300, fara client', len((alte.get('RO0') or [''])[0]) < 420
     and (alte.get('RO0') or [''])[0].endswith('... | stare tichet: - | documente create: niciunul | comenzi: - | facturi: -')),
    ('raportul listei: aprobarile separat de probleme',
     alte.get('RL') == ['Procesare lista tichete terminata (4 tichete):/  - Rezolvate: 1/  - Cu probleme: 1/'
                        '  - Necesita aprobare (comanda facuta, nefacturata): 1//NECESITA APROBARE - cere aprobarea in tichet '
                        '(tichet -> comanda):/  - AFC0000002 -> comanda 70180001 (client 100001)//Tichete cu probleme:/'
                        '  - AFC0000003: lipsa PO']),
    ('raportul listei fara probleme si fara aprobari',
     alte.get('RL0') == ['Procesare lista tichete terminata (2 tichete):/  - Rezolvate: 2/  - Cu probleme: 0']),
    ('v3.78: linia de aprobare ServiceNow', alte.get('LSN') == ['AFC0000004 -> ServiceNow: trimis la aprobare (TST1ABC)']),
    ('v3.78: raportul listei: aprobarea ServiceNow separat de comenzile care cer aprobare in SAP',
     alte.get('RLSN') == ['Procesare lista tichete terminata (5 tichete):/  - Rezolvate: 1/  - Cu probleme: 0/'
                          '  - Necesita aprobare (comanda facuta, nefacturata): 1/  - Aprobare ServiceNow (nu au intrat in SAP): 1//'
                          'NECESITA APROBARE - cere aprobarea in tichet (tichet -> comanda):/  - AFC0000002 -> comanda 70180001 '
                          '(client 100001)//APROBARE SERVICENOW - reia tichetele dupa aprobare:/  - AFC0000004 -> ServiceNow: '
                          'trimis la aprobare (TST1ABC)']),
    ('v3.78: mesajul de la sfarsit pentru un tichet: doar ServiceNow / doar SAP',
     alte.get('AS1') == ['APROBARE SERVICENOW - tichetul nu a intrat in SAP:/  - AFC0000004 -> ServiceNow: in asteptarea aprobarii//'
                         'Detaliile sunt in Log (APROBARE SERVICENOW) si in Rezultate (SARIT).']
     and alte.get('AS2') == ['NECESITA APROBARE - comanda e facuta, dar nefacturata. Cere aprobarea in tichet (tichet -> comanda):/'
                             '  - AFC0000002 -> comanda 70180001//Detaliile sunt in Log si in Rezultate (DE VERIFICAT).']),
    ('contoare_azi: 4 comenzi, 3 facturi, 4 de verificat (si ora ca text); fara randuri -> 0',
     alte.get('CA') == ['4|3|4'] and alte.get('CA0') == ['0|0|0']),
]
rau = 0
for nume, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + nume)
    rau += not ok
if rau:
    print('  obtinut:', randuri, gol, alte)
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % rau)
sys.exit(1 if rau else 0)
