"""Testul formularelor (SablonLogica.bas + legarea valorilor in InterpretorLogica.bas):
ruleaza modulele in LibreOffice Basic (VBASupport) pe formularul de test
fixtures/formular_ppt_test.json (structura formularului PPT, valori anonimizate).
Foloseste temporar biblioteca Basic a profilului LibreOffice separat (tools/.lo-profile) si o curata la sfarsit.
    python3 tools/test_sablon.py
"""
import os, sys, json, subprocess, html, tempfile, csv
from test_interpretor_util import ruleaza, xba, vb, instaleaza, curata

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_sablon_')
OUT = SCR + '/out.txt'
FIX = json.load(open(os.path.join(AICI, 'fixtures', 'formular_ppt_test.json'), encoding='utf-8'))
NR, NC = FIX['nR'], FIX['nC']

def lit(t, v):
    if t == 's':
        return vb(v)
    if t == 'n':
        return repr(float(v)) if isinstance(v, float) and v != int(v) else str(int(v))
    if t == 'd':
        y, m, d = v.split('-')
        return 'DateSerial(%d, %d, %d)' % (int(y), int(m), int(d))
    return 'Empty'

celule = []
for r, c, t, v, f, b, dv, g, ar, ac in FIX['cells']:
    if t:
        celule.append('    V(%d, %d) = %s' % (r, c, lit(t, v)))
    if f:
        celule.append('    F(%d, %d) = True' % (r, c))
    if not b:
        celule.append('    B(%d, %d) = False' % (r, c))
    if dv:
        celule.append('    DV(%d, %d) = True' % (r, c))
    if g:
        celule.append('    G(%d, %d) = True' % (r, c))
    if (ar, ac) != (r, c):
        celule.append('    AR(%d, %d) = %d: AC(%d, %d) = %d' % (r, c, ar, r, c, ac))

def _col_idx(adr):
    litere = ''.join(ch for ch in adr if ch.isalpha()).upper()
    cifre = int(''.join(ch for ch in adr if ch.isdigit()))
    c = 0
    for ch in litere:
        c = c * 26 + (ord(ch) - 64)
    return cifre, c

def _incarca_et_tsv(nume_fis, var_et, var_n):
    rows = [r for r in csv.reader(open(os.path.join(AICI, 'sabloane_livrate', nume_fis), encoding='utf-8'), delimiter='\t')][1:]
    ets = [(_col_idx(r[3]), r[4]) for r in rows if len(r) > 4 and r[1] == 'ETICHETA']
    linii_et = ['    %s = %d: ReDim %s(1 To %d, 1 To 3)' % (var_n, len(ets), var_et, len(ets))]
    for i, ((rr, cc), txt) in enumerate(ets, 1):
        linii_et.append('    %s(%d, 1) = %d: %s(%d, 2) = %d: %s(%d, 3) = %s' % (var_et, i, rr, var_et, i, cc, var_et, i, vb(txt)))
    return '\n'.join(linii_et)

ET_PPT_EN_CODE = _incarca_et_tsv('PPT_EN.tsv', 'etEn', 'nEtEn')
ET_PPT_DE_CODE = _incarca_et_tsv('PPT.tsv', 'etDe', 'nEtDe')
ET_PPT_PTDE_CODE = _incarca_et_tsv('PPT_PTDE.tsv', 'etPtde', 'nEtPtde')
ET_JACKR_CODE = _incarca_et_tsv('JACKR_EP1.tsv', 'etJr', 'nEtJr')
ET_CT_CODE = _incarca_et_tsv('CONTRACTSTEAM_EP1.tsv', 'etCt', 'nEtCt')
# v3.73: foaia Invoice a formularului VO Invoice Request Form (etichetele in B, valori anonimizate in C)
_JR_ET = {3: 'Invoice Number (finance only)', 5: 'Invoice Request Form', 8: 'Account Number: (if app.)', 11: 'Invoice To',
          19: 'Contact Name/Reference No', 20: 'General Ledger Code', 21: 'Cost Centre', 24: 'Amount', 25: 'Net', 26: 'VAT',
          27: 'Gross', 30: 'Text/description to be entered on invoice', 36: 'Please tick if for a service in the EU',
          40: 'Please tick if for goods in the EU', 44: 'Invoice requested by', 45: 'Date', 46: 'Department',
          47: 'Line Manager / Director', 48: 'Please Print Name', 49: 'Date'}
_JR_VAL = {8: 36000001, 11: 'Client Example Ltd', 19: 'FAO Jane Doe / Purchase Order: 97500', 20: 1300000001,
           21: 500001, 24: 'ChrW(163)', 25: 100, 26: 20, 27: 120, 30: 'Example Project VO', 44: 'John Example',
           46: 'Industrial'}
JR_FILL = '\n'.join(['    ReDim VJ(1 To 51, 1 To 3)'] +
                    ['    VJ(%d, 2) = %s' % (r, vb(t)) for r, t in sorted(_JR_ET.items())] +
                    ['    VJ(%d, 3) = %s' % (r, v if isinstance(v, int) or str(v).startswith('ChrW') else vb(v))
                     for r, v in sorted(_JR_VAL.items())])
# v3.96: foaia Invoice a formularului Contracts Team (DCS UK / ROI), valori anonimizate; fata de JackR_EP1 difera
# B26 (VAT cu procentele) si randurile 36-41
_CT_ET = dict(_JR_ET)
_CT_ET.update({26: 'VAT (UK @ 20% ROI @ 23%)', 36: 'DCS for Boilers installed in (enter yes in relevant box)  ',
               37: 'UK', 38: 'ROI (S Ireland)', 41: 'Any other details starting with year:'})
del _CT_ET[40]
_CT_VAL = {8: 66000001, 11: 'Example Installer Ltd', 20: 'GB 1222100065/IE 1222100067', 21: 'N/A', 24: 'Example or Example',
           25: 440, 26: 88, 27: 528, 30: 'Invoice raised to re-claim support', 37: 'Yes',
           41: '2026 Mar 117000001 re-claim re. 8290-000-000000-0000000001', 44: 'Jane Example', 46: 'Contracts Team'}
CT_FILL = '\n'.join(['    ReDim VC(1 To 51, 1 To 3)'] +
                    ['    VC(%d, 2) = %s' % (r, vb(t)) for r, t in sorted(_CT_ET.items())] +
                    ['    VC(%d, 3) = %s' % (r, v if isinstance(v, int) else vb(v)) for r, v in sorted(_CT_VAL.items())])
# Formular PPT in engleza (valori complet anonimizate): etichetele reale din template-ul PTDE_PPT EN
CELULE_PPT_EN = [
    ('B1', 'Individual charging by GS/ACR-DE'), ('R1', 'Instructions and explanations for the form'),
    ('B2', 'Creation of Invoice'), ('I3', 'Fields in red are mandatory '),
    ('C6', 'Gegenstand des Verrechnungsauftrags'),
    ('C8', 'Document Type (invoice/credit note)'), ('G8', 'Invoice'), ('M8', 'Doc. Currency'), ('N8', 'EUR'),
    ('C10', 'Customers (intercompany/third party)'), ('G10', 'Intercompany'),
    ('C12', 'Customer Location (domestic/abroad)'), ('G12', 'Domestic (within DE)'), ('M12', 'Reference:'),
    ('G15', 'PTDE_PPT'),
    ('C20', 'Detailed description of services '), ('G20', 'Service description example'),
    ('C21', 'Text is copied in to the invoice'), ('C22', 'Please pay attention to language '),
    ('C24', 'Period and date of service'), ('G24', '2026-11-01'),
    ('C26', 'Type of services '), ('G26', 'Overhead costs (SGK)'),
    ('G27', 'Order Type:'), ('H27', 'ZLA3'), ('K27', 'Order reason:'), ('L27', 'SGK'),
    ('G29', 'GL-account:'), ('H29', 'Revenue'),
    ('C31', 'SCB-Idicator'), ('H32', "'(1) only necessary for billing outside Germany"),
    ('C33', 'Items'), ('C34', 'Pos.'), ('D34', 'Material Number'), ('G34', 'Quantity '),
    ('H34', 'Price each piece (net)'), ('I34', 'Sender CO object in the GmbH (3) '),
    ('K34', 'Recipient CO object'), ('M34', 'Description of the position'), ('O34', 'Total amount'),
    ('C44', 'Contact person (Deparment/Name)'), ('C45', 'Name/Depatrment. will be listed on the document'),
    ('J46', 'Sales organization: '), ('K46', '0060 (PTDE)'),
    ('J47', 'Plant/Organization: '), ('K47', '0820 Example Plant'),
    ('H52', 'Continent'), ('J52', 'Country'), ('L52', 'City'), ('N52', 'Customer'),
    ('C53', 'Location / entity of the recipient'), ('C56', 'Customer '), ('C58', 'SP-No:'), ('D58', '900001'),
    ('C64', 'VAT ID No.'), ('C68', 'Name and department of service recipient '),
    ('C69', 'Name and department are copied to document'),
    ('C75', 'Contract number'), ('C85', 'Notification to GS/ACR-DE for charging (is not copied to document)'),
    ('C90', ' Version '), ('G90', '2025-02-26'),
]
PPT_EN_FILL = '\n'.join('    VEn(%d, %d) = %s' % (_col_idx(a)[0], _col_idx(a)[1], vb(t)) for a, t in CELULE_PPT_EN)

test = r'''Option VBASupport 1
Option Explicit

Private V(1 To %(nR)d, 1 To %(nC)d) As Variant
Private F(1 To %(nR)d, 1 To %(nC)d) As Variant
Private B(1 To %(nR)d, 1 To %(nC)d) As Variant
Private DV(1 To %(nR)d, 1 To %(nC)d) As Variant
Private G(1 To %(nR)d, 1 To %(nC)d) As Variant
Private AR(1 To %(nR)d, 1 To %(nC)d) As Variant
Private AC(1 To %(nR)d, 1 To %(nC)d) As Variant

Private Sub Umple()
    Dim r As Long, c As Long
    For r = 1 To %(nR)d
        For c = 1 To %(nC)d
            V(r, c) = Empty
            F(r, c) = False
            B(r, c) = True
            DV(r, c) = False
            G(r, c) = False
            AR(r, c) = r
            AC(r, c) = c
        Next c
    Next r
%(celule)s
End Sub

Sub Main()
    Dim fis As Integer
    Dim campuri As Variant, etichete As Variant
    Dim nCampuri As Long, nEtichete As Long
    Dim i As Long, r As Long, c As Long
    Dim V2() As Variant, V3() As Variant
    Dim VEn(1 To 90, 1 To 18) As Variant
    Dim etEn() As Variant, nEtEn As Long
    Dim etDe() As Variant, nEtDe As Long
    Dim etPtde() As Variant, nEtPtde As Long
    Dim etJr() As Variant, nEtJr As Long, VJ() As Variant
    Dim etCt() As Variant, nEtCt As Long, VC() As Variant
    Dim nPeLoc As Long, nMutate As Long, dif As String, st As String
    Dim forma As String, p As Long

    fis = FreeFile
    Open "%(out)s" For Output As #fis
    On Error GoTo Eroare
    Umple
    SablonLogica.AnalizeazaFoaie V, F, B, DV, G, AR, AC, %(nR)d, %(nC)d, campuri, nCampuri, etichete, nEtichete
    For i = 1 To nCampuri
        Print #fis, "CAMP" & Chr(9) & SablonLogica.Adresa(campuri(i, 2), campuri(i, 3)) & Chr(9) & campuri(i, 1) & Chr(9) & campuri(i, 5) & Chr(9) & campuri(i, 7)
    Next i
    For i = 1 To nEtichete
        Print #fis, "ET" & Chr(9) & SablonLogica.Adresa(etichete(i, 1), etichete(i, 2)) & Chr(9) & Left(etichete(i, 3), 50)
    Next i

    ' 1. acelasi formular
    st = SablonLogica.ComparaEtichete(V, %(nR)d, %(nC)d, etichete, nEtichete, nPeLoc, nMutate, dif)
    Print #fis, "REC_ACELASI" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' 2. alt cod de formular (P13 in loc de PPT)
    ReDim V2(1 To %(nR)d, 1 To %(nC)d)
    For r = 1 To %(nR)d
        For c = 1 To %(nC)d
            V2(r, c) = V(r, c)
        Next c
    Next r
    V2(15, 7) = "PTDE_P13"
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etichete, nEtichete, nPeLoc, nMutate, dif)
    Print #fis, "REC_P13" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' 3. alte valori completate (alt client, alt pret): tot acelasi formular
    For r = 1 To %(nR)d
        For c = 1 To %(nC)d
            V2(r, c) = V(r, c)
        Next c
    Next r
    V2(8, 7) = "Gutschrift"
    V2(56, 8) = "Alt Client SRL (123456)"
    V2(35, 8) = 99.5
    V2(44, 8) = "Altcineva"
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etichete, nEtichete, nPeLoc, nMutate, dif)
    Print #fis, "REC_ALTEVALORI" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' 4. un rand inserat sus (formularul mutat)
    For r = %(nR)d To 1 Step -1
        For c = 1 To %(nC)d
            If r = 1 Then V2(r, c) = Empty Else V2(r, c) = V(r - 1, c)
        Next c
    Next r
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etichete, nEtichete, nPeLoc, nMutate, dif)
    Print #fis, "REC_MUTAT" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' 5. alt fisier (de incarcat in SAP, fara formular)
    ReDim V2(1 To 5, 1 To 4)
    V2(1, 1) = "Material": V2(1, 2) = "Menge": V2(1, 3) = "Kunde": V2(1, 4) = "Preis"
    V2(2, 1) = "X1": V2(2, 2) = 3: V2(2, 3) = 100200: V2(2, 4) = 12.5
    st = SablonLogica.ComparaEtichete(V2, 5, 4, etichete, nEtichete, nPeLoc, nMutate, dif)
    Print #fis, "REC_ALTFISIER" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' 6. v3.61: PPT in engleza (PPT_EN.tsv) si PPT in germana cu GS/ACR-DE (PPT.tsv)
%(et_ppt_en)s
%(et_ppt_de)s
%(et_ppt_ptde)s
%(ppt_en_fill)s
    st = SablonLogica.ComparaEtichete(VEn, 90, 18, etEn, nEtEn, nPeLoc, nMutate, dif)
    Print #fis, "REC_EN_OK" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' varianta EN cu GS/OBC, Description of the post si greseli de ortografie corectate -> tot RECUNOSCUT
    VEn(1, 2) = "Individual charging by GS/OBC"
    VEn(31, 3) = "SCB-Indicator"
    VEn(34, 13) = "Description of the post"
    VEn(44, 3) = "Contact person (Department/Name)"
    st = SablonLogica.ComparaEtichete(VEn, 90, 18, etEn, nEtEn, nPeLoc, nMutate, dif)
    Print #fis, "REC_EN_VAR_OK" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' PTDE_P13 in engleza -> VARIANTA (G15 diferit)
    VEn(15, 7) = "PTDE_P13"
    st = SablonLogica.ComparaEtichete(VEn, 90, 18, etEn, nEtEn, nPeLoc, nMutate, dif)
    Print #fis, "REC_EN_P13" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' formular EN mutat cu un rand in jos -> VARIANTA
    VEn(15, 7) = "PTDE_PPT"
    ReDim V2(1 To 90, 1 To 18)
    For r = 90 To 1 Step -1
        For c = 1 To 18
            If r = 1 Then V2(r, c) = Empty Else V2(r, c) = VEn(r - 1, c)
        Next c
    Next r
    st = SablonLogica.ComparaEtichete(V2, 90, 18, etEn, nEtEn, nPeLoc, nMutate, dif)
    Print #fis, "REC_EN_MUTAT" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' PPT in germana cu departamentul redenumit GS/ACR-DE -> RECUNOSCUT de PPT.tsv
    ReDim V2(1 To %(nR)d, 1 To %(nC)d)
    For r = 1 To %(nR)d
        For c = 1 To %(nC)d
            V2(r, c) = V(r, c)
        Next c
    Next r
    V2(1, 2) = "Einzelbeauftragung an GS/ACR-DE"
    V2(85, 3) = "Mitteilung an GS/ACR-DE"
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etDe, nEtDe, nPeLoc, nMutate, dif)
    Print #fis, "REC_DE_ACR" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' v3.72: PPT_PTDE (G15 = PTDE si C39 cu "(3) ") -> RECUNOSCUT de PPT_PTDE.tsv, inclusiv cu randuri mutate; PTDE_P13 -> VARIANTA
    V2(15, 7) = "PTDE"
    V2(39, 3) = "(3) Buchung auf Kostenträger (z.B. KST) ist nur bei Kontierung mit Sachkonto GK-Weiterverrechnung mit CO-Objekt möglich"
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etPtde, nEtPtde, nPeLoc, nMutate, dif, True)
    Print #fis, "REC_PTDE_OK" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ReDim V3(1 To %(nR)d + 2, 1 To %(nC)d)
    For r = 1 To 37
        For c = 1 To %(nC)d
            V3(r, c) = V2(r, c)
        Next c
    Next r
    For r = 38 To %(nR)d
        For c = 1 To %(nC)d
            V3(r + 2, c) = V2(r, c)
        Next c
    Next r
    st = SablonLogica.ComparaEtichete(V3, %(nR)d + 2, %(nC)d, etPtde, nEtPtde, nPeLoc, nMutate, dif, True)
    Print #fis, "REC_PTDE_MOBIL" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    V2(15, 7) = "PTDE_P13"
    st = SablonLogica.ComparaEtichete(V2, %(nR)d, %(nC)d, etPtde, nEtPtde, nPeLoc, nMutate, dif, True)
    Print #fis, "REC_PTDE_P13" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' v3.73: JackR_EP1 (VO Invoice Request Form): foaia Invoice -> RECUNOSCUT; foaia Credit -> nu e Invoice;
    ' formularul PPT nu e JackR_EP1
%(et_jackr)s
%(jr_fill)s
    st = SablonLogica.ComparaEtichete(VJ, 51, 3, etJr, nEtJr, nPeLoc, nMutate, dif)
    Print #fis, "REC_JR_OK" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    VJ(3, 2) = "Credit Number (finance only)": VJ(5, 2) = "Credit Request Form": VJ(11, 2) = "Credit To"
    VJ(30, 2) = "Text/description to be entered on credit": VJ(44, 2) = "Credit requested by"
    st = SablonLogica.ComparaEtichete(VJ, 51, 3, etJr, nEtJr, nPeLoc, nMutate, dif)
    Print #fis, "REC_JR_CREDIT" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    st = SablonLogica.ComparaEtichete(V, %(nR)d, %(nC)d, etJr, nEtJr, nPeLoc, nMutate, dif)
    Print #fis, "REC_JR_PPT" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    ' v3.96: ContractsTeam_EP1: formularul lui -> RECUNOSCUT (si nu JackR_EP1); formularul JackR_EP1 nu e ContractsTeam
%(et_ct)s
%(ct_fill)s
    st = SablonLogica.ComparaEtichete(VC, 51, 3, etCt, nEtCt, nPeLoc, nMutate, dif)
    Print #fis, "REC_CT_OK" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
    st = SablonLogica.ComparaEtichete(VC, 51, 3, etJr, nEtJr, nPeLoc, nMutate, dif)
    Print #fis, "REC_CT_CA_JR" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif
%(jr_fill)s
    st = SablonLogica.ComparaEtichete(VJ, 51, 3, etCt, nEtCt, nPeLoc, nMutate, dif)
    Print #fis, "REC_JR_CA_CT" & Chr(9) & st & Chr(9) & nPeLoc & Chr(9) & nMutate & Chr(9) & dif

    ' formatare si potrivire
    Print #fis, "FMT" & Chr(9) & SablonLogica.FormateazaCamp(1319.2, "1,319.20", "0,00") & Chr(9) & _
        SablonLogica.FormateazaCamp(1319.2, "", "#.##0,00") & Chr(9) & SablonLogica.FormateazaCamp(1319.2, "", "0.##") & Chr(9) & _
        SablonLogica.FormateazaCamp(4500000001, "", "0") & Chr(9) & SablonLogica.FormateazaCamp(1234567.891, "", "#,##0.00") & Chr(9) & _
        SablonLogica.FormateazaCamp(DateSerial(2026, 11, 6), "11-06-26", "dd.mm.yyyy") & Chr(9) & _
        SablonLogica.FormateazaCamp(DateSerial(2026, 3, 5), "", "d.m.yyyy") & Chr(9) & _
        SablonLogica.FormateazaCamp("Kunde Beispiel AG (900001)", "Kunde Beispiel AG (900001)", "PARANTEZE") & Chr(9) & _
        SablonLogica.FormateazaCamp("0060 (PTDE)", "0060 (PTDE)", "PRIMUL") & Chr(9) & _
        SablonLogica.FormateazaCamp("PT Leistung for PO 4500000001", "PT Leistung for PO 4500000001", "CIFRE") & Chr(9) & _
        SablonLogica.FormateazaCamp(0.995, "", "0,00") & Chr(9) & SablonLogica.FormateazaCamp(-12.5, "", "0,##")
    p = SablonLogica.PotrivesteCamp("1319,2", 1319.2, "1,319.20", forma)
    Print #fis, "POT" & Chr(9) & "1319,2" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("1.319,20", 1319.2, "1,319.20", forma)
    Print #fis, "POT" & Chr(9) & "1.319,20" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("900001", "Kunde Beispiel AG (900001)", "Kunde Beispiel AG (900001)", forma)
    Print #fis, "POT" & Chr(9) & "900001" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("06.11.2026", DateSerial(2026, 11, 6), "11-06-26", forma)
    Print #fis, "POT" & Chr(9) & "06.11.2026" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("0060", "0060 (PTDE)", "0060 (PTDE)", forma)
    Print #fis, "POT" & Chr(9) & "0060" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("zla3", "ZLA3", "ZLA3", forma)
    Print #fis, "POT" & Chr(9) & "zla3" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("PT Leistung Q2/3.26", "PT Leistung Q2/3.26 _Invoicing to DC for PO 4500000001", "PT Leistung Q2/3.26 _Invoicing to DC for PO 4500000001", forma)
    Print #fis, "POT" & Chr(9) & "prefix" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("12345" & Chr(13) & Chr(10), "12345", "12345", forma)
    Print #fis, "POT" & Chr(9) & "lipit cu Enter" & Chr(9) & p & Chr(9) & forma
    p = SablonLogica.PotrivesteCamp("777", "12345", "12345", forma)
    Print #fis, "POT" & Chr(9) & "nimic" & Chr(9) & p & Chr(9) & forma
    ' v3.9: textul mai lung decat campul SAP (Description = 40) si clientul fara paranteza (numarul e in AG-Nr)
    Print #fis, "STG" & Chr(9) & SablonLogica.FormateazaCamp("Verrechnung Leistung Beispiel - Abwicklung Werk Beispielstadt 2026", "Verrechnung Leistung Beispiel - Abwicklung Werk Beispielstadt 2026", "STANGA:40") & Chr(9) & _
        SablonLogica.FormateazaCamp("Kunde Beispiel AG", "Kunde Beispiel AG", "PARANTEZE") & Chr(9) & SablonLogica.FormateazaCamp(900001, "900001", "")
    ' v3.9: PO fara "PO" in fata; K35 pe rand nou in text, doar daca lipseste din descriere
    Print #fis, "FPO" & Chr(9) & SablonLogica.FormateazaCamp("PO 12345678", "PO 12345678", "FARA_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp(4500000001, "4,5E+09", "FARA_PO") & Chr(9) & SablonLogica.FormateazaCamp("PO:4711", "PO:4711", "FARA_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("POLAND 12", "POLAND 12", "FARA_PO") & Chr(9) & SablonLogica.FormateazaCamp("1000000001; 700001", "1000000001; 700001", "FARA_PO")
    Print #fis, "RND" & Chr(9) & Replace(SablonLogica.RandNouDacaLipseste("Leistung Beispiel, PO 12345678", "PO 12345678", "PO 12345678"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("Leistung for PO 4500000001", 4500000001, "4,5E+09"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("Verrechnung Beispiel 2026 Order number:4500000002", "1000000001; 700001", "1000000001; 700001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("Rechnung 412345 Beispiel", "12345", "12345"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("Beispiel 12345678", "PO 12345678", "PO 12345678"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("", "PO 12345678", "PO 12345678"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.FormateazaCamp("PO 12345678", "PO 12345678", "RAND_NOU_DACA_LIPSESTE"), vbCrLf, "/")
    Print #fis, "SUB" & Chr(9) & Replace(SablonLogica.CampuriDinText("{F:Menge [1]|0,00} si {F:Auftragsart} {F:Menge [1]}"), Chr(10), "/")
    ' v3.10: formularul W04 - PO din Vertragsnummer (doar daca incepe cu PO), eticheta fara cifre nu e PO,
    ' ZLAW/S30 -> ZLA3/SGK, campuri legate cu + (text simplu)
    Print #fis, "DPO" & Chr(9) & SablonLogica.FormateazaCamp("PO8700000001", "PO8700000001", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("Verrechnungsmodel PT-DC", "Verrechnungsmodel PT-DC", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("POLAND 123456", "POLAND 123456", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("8700000001", "8700000001", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("PO-Nr. 4711234", "PO-Nr. 4711234", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("Kostenstelle", "Kostenstelle", "FARA_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp(Empty, "", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("E-Mail 17.11.2026, PO 7700012345", "E-Mail 17.11.2026, PO 7700012345", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("Support / PO 4500123456", "Support / PO 4500123456", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("REPORT 123456", "REPORT 123456", "DOAR_PO") & Chr(9) & _
        SablonLogica.FormateazaCamp("E-Mail PO", "E-Mail PO", "DOAR_PO")
    ' v3.16: LIPSA = "DA" doar cand campul e gol (pentru DACA: un bloc care ruleaza doar fara valoarea aceea)
    Print #fis, "LIP" & Chr(9) & SablonLogica.FormateazaCamp(Empty, "", "LIPSA") & Chr(9) & _
        SablonLogica.FormateazaCamp("   ", "   ", "LIPSA") & Chr(9) & _
        SablonLogica.FormateazaCamp("555 - Engineering services", "555 - Engineering services", "LIPSA") & Chr(9) & _
        SablonLogica.FormateazaCamp(555, "555", "lipsa")
    ' v3.19: materialul cu cod in paranteza ("F01S7700A3 (MAE)") -> doar numarul; fara paranteza -> gol (pasul
    ' Material are atunci a doua varianta, valoarea intreaga)
    Print #fis, "MAT" & Chr(9) & SablonLogica.FormateazaCamp("F01S7700A3 (MAE)", "F01S7700A3 (MAE)", "FARA_PARANTEZE") & Chr(9) & _
        SablonLogica.FormateazaCamp("F.01S.160.0AC", "F.01S.160.0AC", "FARA_PARANTEZE")
    ' v3.20: COD:3 = primul cuvant doar daca are exact 3 cifre (SCB Ind.); FARA_COD:3 = DA cand nu e un astfel de cod
    Print #fis, "COD" & Chr(9) & SablonLogica.FormateazaCamp("555 - Engineering services", "555 - Engineering services", "COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp("Empty", "Empty", "COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp(Empty, "", "COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp("5555 x", "5555 x", "COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp(217, "217", "cod:3") & Chr(9) & _
        SablonLogica.FormateazaCamp("555 - Engineering services", "555 - Engineering services", "FARA_COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp("Empty", "Empty", "FARA_COD:3") & Chr(9) & _
        SablonLogica.FormateazaCamp(Empty, "", "FARA_COD:3")
    ' v4.06: SCB_PT / FARA_SCB_PT fara context = COD:3 / FARA_COD:3 (ZLA3 / SRD il decide Sabloane)
    Print #fis, "SCBPT" & Chr(9) & SablonLogica.FormateazaCamp("555 - Engineering services", "555 - Engineering services", "SCB_PT") & Chr(9) & _
        SablonLogica.FormateazaCamp("Empty", "Empty", "scb_pt") & Chr(9) & _
        SablonLogica.FormateazaCamp("555 - Engineering services", "555 - Engineering services", "FARA_SCB_PT") & Chr(9) & _
        SablonLogica.FormateazaCamp("Empty", "Empty", "FARA_SCB_PT")
    ' v3.10: PO-ul din Vertragsnummer si in textul facturii, pe rand nou, doar daca e PO si nu e deja in text
    Dim txtW As String
    txtW = "Leistung Beispiel Q3" & SablonLogica.RandNouDacaLipseste("Leistung Beispiel Q3", "Kostenstelle 700001", "Kostenstelle 700001")
    Print #fis, "RPO" & Chr(9) & Replace(txtW & SablonLogica.RandNouPO(txtW, "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung Beispiel PO 8700000001", "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung PO8700000001 Beispiel", "PO 8700000001", "PO 8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Bestellung 8700000001" & vbCrLf & "Kostenstelle 700001", "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung 48700000001", "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung", "Verrechnungsmodel PT-DC", "Verrechnungsmodel PT-DC"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung", Empty, ""), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("", "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.FormateazaCamp("PO-Nr. 8700000002", "PO-Nr. 8700000002", "RAND_NOU_PO"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung PO-Nr. 8700000001", "PO8700000001", "PO8700000001"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung Beispiel", "E-Mail 17.11.2026, PO 7700012345", "E-Mail 17.11.2026, PO 7700012345"), vbCrLf, "/") & Chr(9) & _
        Replace(SablonLogica.RandNouPO("Leistung 7700012345", "E-Mail 17.11.2026, PO 7700012345", "E-Mail 17.11.2026, PO 7700012345"), vbCrLf, "/")
    Print #fis, "INL" & Chr(9) & SablonLogica.FormateazaCamp("ZLAW", "ZLAW", "INLOCUIESTE:ZLAW=ZLA3") & Chr(9) & _
        SablonLogica.FormateazaCamp("ZLA3", "ZLA3", "INLOCUIESTE:ZLAW=ZLA3") & Chr(9) & _
        SablonLogica.FormateazaCamp(" s30 ", " s30 ", "INLOCUIESTE:S30=SGK") & Chr(9) & _
        SablonLogica.FormateazaCamp("S31", "S31", "INLOCUIESTE:S30=SGK;S31=SGX") & Chr(9) & _
        SablonLogica.FormateazaCamp("SGK", "SGK", "INLOCUIESTE:S30=SGK")
    ' v3.21: "*" = orice alta valoare (conditia de pret: ZLA8 + SAN -> ZR02, altfel ZR03)
    Print #fis, "INS" & Chr(9) & SablonLogica.FormateazaCamp("ZLA8 SAN", "ZLA8 SAN", "INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03") & Chr(9) & _
        SablonLogica.FormateazaCamp("ZLA3 SGK", "ZLA3 SGK", "INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03") & Chr(9) & _
        SablonLogica.FormateazaCamp("zla8 san", "zla8 san", "INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03") & Chr(9) & _
        SablonLogica.FormateazaCamp("ZLA8 SGK", "ZLA8 SGK", "INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03") & Chr(9) & _
        SablonLogica.FormateazaCamp("S31", "S31", "INLOCUIESTE:*=X;S31=SGX")
    ' v3.28: coloana unui export: litera (B) sau numele din capul de tabel ("SD Doc."), fara majuscule/spatii la capete
    Dim cap As Variant
    cap = Array("Status", "Message", " SD Doc. ", "Order Group")
    ' v3.29: un pas foloseste formularul daca scrie valori din el ({F:...}) sau il incarca intreg ({CALE_FISIER}, de ex. POE)
    Print #fis, "PFF" & Chr(9) & SablonLogica.PasFolosesteFormular("{F:Menge [1]|0,##}") & Chr(9) & _
        SablonLogica.PasFolosesteFormular("{CALE_FISIER}") & Chr(9) & SablonLogica.PasFolosesteFormular("/nVF04") & Chr(9) & _
        SablonLogica.PasFolosesteFormular("{NUME_FISIER}_ORDERS_{STAMP}")
    ' v3.32: facturile in ordinea comenzilor. VF04 factureaza in ordinea client (Sold-to), apoi comanda; numerele
    ' de factura cresc in acea ordine. Date anonimizate din rularea S4 din 18.11.2026 (25 comenzi, 6 clienti).
    Dim com As String, cli As String, fac As String, k As Long
    Dim cliV As Variant
    cliV = Array(1,1,1,1,1,1,1, 3,3,3,3,3, 2,2,2,2,2, 5,5,5,5, 6,6, 4, 5)
    For k = 0 To 24
        com = com & IIf(k > 0, vbCrLf, "") & CStr(1001 + k)
        cli = cli & IIf(k > 0, vbCrLf, "") & CStr(200000 + cliV(k))
        fac = fac & IIf(k > 0, vbCrLf, "") & "F" & Format(k + 1, "00")
    Next k
    Print #fis, "FOC" & Chr(9) & Replace(SablonLogica.FacturiInOrdineaComenzilor(com, cli, fac), vbCrLf, ",") & Chr(9) & _
        SablonLogica.FacturiInOrdineaComenzilor("1001" & vbCrLf & "1002", "200001" & vbCrLf & "200001", "F01") & Chr(9) & _
        Replace(SablonLogica.FacturiInOrdineaComenzilor("1002" & vbCrLf & "1001", "200001" & vbCrLf & "200001", "F02" & vbCrLf & "F01"), vbCrLf, ",")
    Print #fis, "COL" & Chr(9) & SablonLogica.ColoanaExport("B", cap) & Chr(9) & SablonLogica.ColoanaExport("sd doc.", cap) & Chr(9) & _
        SablonLogica.ColoanaExport("Lipsa", cap) & Chr(9) & SablonLogica.ColoanaExport("AA", cap) & Chr(9) & _
        SablonLogica.ColoanaExport("Sold-To Party|Order Group", cap) & Chr(9) & SablonLogica.ColoanaExport("Lipsa1|Lipsa2", cap)
    ' v3.10: un nume de camp nu e adresa (fara Overflow la nume lungi); adresele adevarate A..XFD
    Dim ar As Long, ac As Long, adr As Variant, linieAdr As String
    linieAdr = "ADR"
    For Each adr In Array("L35", "XFD1048576", "Vertragsnummer", "Auftraggeber (AG)", "ABCD1", "XFE1", "A0", "$K$35")
        linieAdr = linieAdr & Chr(9) & SablonLogica.CitesteAdresa(CStr(adr), ar, ac) & ":" & ar & "," & ac
    Next adr
    Print #fis, linieAdr
    Print #fis, "TXS" & Chr(9) & SablonLogica.TextSimplu(123456, "123456") & Chr(9) & SablonLogica.TextSimplu("Kostenstelle", "Kostenstelle") & Chr(9) & _
        Replace(SablonLogica.RandNouDacaLipseste("Leistung W04 2026", "Kostenstelle 123456", "Kostenstelle 123456"), vbCrLf, "/")
    Print #fis, "TLC" & Chr(9) & SablonLogica.FormateazaCamp("GBP", "GBP", "INLOCUIESTE:GBP=TAB;*=TAB*2") & Chr(9) & _
        SablonLogica.FormateazaCamp("EUR", "EUR", "INLOCUIESTE:GBP=TAB;*=TAB*2") & Chr(9) & _
        SablonLogica.FormateazaCamp("usd", "usd", "INLOCUIESTE:GBP=TAB;*=TAB*2") & Chr(9) & _
        SablonLogica.FormateazaCamp("GBP", "GBP", "INLOCUIESTE:GBP=CTRL+TAB*2 TAB;*=TAB*9") & Chr(9) & _
        SablonLogica.FormateazaCamp("EUR", "EUR", "INLOCUIESTE:GBP=CTRL+TAB*2 TAB;*=TAB*9")
    Dim baza As String
    Print #fis, "IDX" & Chr(9) & SablonLogica.IndexTabel("Preis pro ME [2]", baza) & Chr(9) & baza & Chr(9) & SablonLogica.IndexTabel("Auftragsart", baza)
    Print #fis, "SFARSIT"
    Close #fis
    Exit Sub
Eroare:
    Print #fis, "EROARE " & Err.Number & ": " & Err.Description & " (linia " & Erl & ")"
    Close #fis
End Sub
''' % dict(nR=NR, nC=NC, celule='\n'.join(celule), out=OUT,
           et_ppt_en=ET_PPT_EN_CODE, et_ppt_de=ET_PPT_DE_CODE, et_ppt_ptde=ET_PPT_PTDE_CODE, ppt_en_fill=PPT_EN_FILL,
           et_jackr=ET_JACKR_CODE, jr_fill=JR_FILL, et_ct=ET_CT_CODE, ct_fill=CT_FILL)

module = ['SablonLogica', 'TestSablon']
instaleaza({'SablonLogica': os.path.join(AICI, '..', 'vba', 'SablonLogica.bas')}, {'TestSablon': test})
if os.path.exists(OUT):
    os.remove(OUT)
r = ruleaza('Standard.TestSablon.Main', 150)
curata(module)
if not os.path.exists(OUT):
    print('NU A RULAT. exit', r.returncode, r.stdout[-2000:], r.stderr[-2000:])
    sys.exit(1)
brut = open(OUT, 'rb').read()
try:
    out = brut.decode('utf-8')
except UnicodeDecodeError:
    out = brut.decode('latin-1')
if '--arata' in sys.argv:
    print(out)
linii = [l.split('\t') for l in out.splitlines()]
campuri = {l[1]: l[2] for l in linii if l[0] == 'CAMP'}
tipuri = {l[1]: l[3] for l in linii if l[0] == 'CAMP'}
etichete = {l[1]: l[2] for l in linii if l[0] == 'ET'}
rec = {l[0]: l[1:] for l in linii if l[0].startswith('REC_')}
fmt = [l for l in linii if l[0] == 'FMT']
fmt = fmt[0][1:] if fmt else []
pot = {l[1]: (l[2], l[3] if len(l) > 3 else '') for l in linii if l[0] == 'POT'}
alte = {l[0]: l[1:] for l in linii if l[0] in ('SUB', 'IDX', 'STG', 'FPO', 'RND', 'DPO', 'INL', 'TXS', 'ADR', 'RPO', 'LIP', 'MAT', 'COD', 'SCBPT', 'INS', 'COL', 'PFF', 'FOC', 'TLC')}
# v3.9: fiecare {F:camp} din pasii livrati (pasi_livrate/*.tsv) e un camp al formularului
import re, glob
lipsa_livrate = []
# v3.48 / v3.57: fiecare formular livrat legat de un sistem (de ex. Spares si Chargeable -> EP1)
# trebuie sa aiba toate campurile {F:...} folosite de pasii acelui sistem
import csv as _csv
sabloane_sistem = {}
for _c in sorted(glob.glob(os.path.join(AICI, 'sabloane_livrate', '*.tsv'))):
    _r = [x for x in _csv.reader(open(_c, encoding='utf-8'), delimiter='\t')][1:]
    _sis = [x[6] for x in _r if len(x) > 6 and x[1] == 'SABLON' and x[2] != 'PDF' and x[6]]
    if _sis:
        sabloane_sistem.setdefault(_sis[0], []).append((os.path.basename(_c), {x[4] for x in _r if len(x) > 4 and x[1] == 'CAMP'}))
for cale in glob.glob(os.path.join(AICI, 'pasi_livrate', '*.tsv')):
    sis = os.path.splitext(os.path.basename(cale))[0]
    lista = sabloane_sistem.get(sis, [('fixture', set(campuri.values()))])
    # v3.85: un bloc cu DACA {BUSINESS_AREA} / {INTERCOMPANY} ruleaza doar la Intercompany_EP1, unul cu
    # DACA {ITEM2_STANDARD} doar la celelalte formulare Excel ale sistemului.
    bloc_ic = {}
    for rand in open(cale, encoding='utf-8'):
        _p = rand.rstrip('\n').split('\t')
        if len(_p) > 6 and _p[5] == 'DACA':
            if re.search(r'\{(BUSINESS_AREA|FARA_BUSINESS_AREA|INTERCOMPANY)\}', _p[6]):
                bloc_ic[_p[2]] = True
            elif '{ITEM2_STANDARD}' in _p[6]:
                bloc_ic[_p[2]] = False
    for rand in open(cale, encoding='utf-8'):
        _p = rand.rstrip('\n').split('\t')
        _ic = bloc_ic.get(_p[2]) if len(_p) > 2 else None
        lista_rand = [x for x in lista if _ic is None or (x[0] == 'INTERCOMPANY_EP1.tsv') == _ic]
        for m in re.finditer(r'\{F:([^}|]*)(\|[^}]*)?\}', rand.split('\t')[6] if rand.count('\t') >= 6 else ''):
            # v3.10: "camp+L35" = campul impreuna cu o celula (adresa) sau alt camp
            for parte in m.group(1).split('+'):
                parte = parte.strip()
                if not re.fullmatch(r'[A-Z]{1,3}[0-9]{1,5}', parte):
                    for nume_sab, permise in lista_rand:
                        # v3.96: la ContractsTeam_EP1 (fara PO) forma TEXT_PO_EP1 citeste Any other details
                        # (Sabloane.DesparteCamp)
                        camp_sab = parte
                        if nume_sab == 'CONTRACTSTEAM_EP1.tsv' and (m.group(2) or '').upper() == '|TEXT_PO_EP1':
                            camp_sab = 'Any Other Details'
                        if camp_sab not in permise:
                            lipsa_livrate.append('%s (%s): %s' % (os.path.basename(cale), nume_sab, parte))
if any(l[0].startswith('EROARE') for l in linii):
    print([l for l in linii if l[0].startswith('EROARE')])
verificari = [
    ('G8 Belegart', campuri.get('G8') == 'Belegart (Rechnung / Gutschrift)'),
    ('N8 Dok.Waehrung', campuri.get('N8') == 'Dok.Währung'),
    ('H27 Auftragsart (formula)', campuri.get('H27') == 'Auftragsart'),
    ('L27 Auftragsgrund', campuri.get('L27') == 'Auftragsgrund'),
    ('G20 Leistungsbeschreibung', campuri.get('G20') == 'Detaillierte Leistungsbeschreibung'),
    ('G24 data', campuri.get('G24') == 'Leistungszeitraum bzw -datum' and tipuri.get('G24') == 'DATA'),
    ('D35 SNR-Nr. [1]', campuri.get('D35') == 'SNR-Nr. [1]'),
    ('G35 Menge [1]', campuri.get('G35') == 'Menge [1]'),
    ('H35 Preis [1] (blocat, numar)', campuri.get('H35') == 'Preis pro ME [1]' and tipuri.get('H35') == 'NUMAR'),
    ('D36 SNR-Nr. [2] (gol)', campuri.get('D36') == 'SNR-Nr. [2]' and tipuri.get('D36') == 'GOL'),
    ('D37 SNR-Nr. [3]', campuri.get('D37') == 'SNR-Nr. [3]'),
    ('J35 sub acelasi cap ca I35', campuri.get('I35') == 'Sender-CO-Objekt in der GmbH (3) [1]' and campuri.get('J35', '').endswith(' J35')),
    ('fara rand 4 in tabel (O38)', campuri.get('O38') == 'O38' and not any(n.endswith('[4]') for n in campuri.values())),
    ('H53 Kontinent (tabel de 1 rand)', campuri.get('H53') == 'Kontinent' and campuri.get('N53') == 'Kunde'),
    ('H56 Auftraggeber', campuri.get('H56') == 'Auftraggeber (AG)'),
    ('D58 AG-Nr (formula)', campuri.get('D58') == 'AG-Nr'),
    ('K46 Verkaufsorganisation', campuri.get('K46') == 'Verkaufsorganisation'),
    ('N12 Referenz (gol, cu eticheta)', campuri.get('N12') == 'Referenz'),
    ('G90 Version', campuri.get('G90') == 'Version'),
    ('fara campuri goale fara eticheta (G9, K24)', 'G9' not in campuri and 'K24' not in campuri and 'O8' not in campuri),
    ('G15 PTDE_PPT e eticheta', etichete.get('G15') == 'PTDE_PPT'),
    ('C8 e eticheta, G8 nu', 'C8' in etichete and 'G8' not in etichete),
    ('simbolul din D59 nu e eticheta', 'D59' not in etichete),
    ('H35 (numar blocat) nu e eticheta', 'H35' not in etichete),
    ('acelasi formular -> RECUNOSCUT', rec.get('REC_ACELASI', [''])[0] == 'RECUNOSCUT'),
    ('alt cod (P13) -> VARIANTA, cu G15', rec.get('REC_P13', [''])[0] == 'VARIANTA' and 'G15' in rec['REC_P13'][3]),
    ('alte valori -> tot RECUNOSCUT', rec.get('REC_ALTEVALORI', [''])[0] == 'RECUNOSCUT'),
    ('rand inserat -> VARIANTA (etichete mutate)', rec.get('REC_MUTAT', [''])[0] == 'VARIANTA' and int(rec['REC_MUTAT'][2]) > 20),
    ('alt fisier -> NIMIC', rec.get('REC_ALTFISIER', [''])[0] == 'NIMIC'),
    ('PPT_EN (v3.61): formular engleza GS/ACR-DE -> RECUNOSCUT', rec.get('REC_EN_OK', [''])[0] == 'RECUNOSCUT'),
    ('PPT_EN (v3.61): formular engleza GS/OBC / post / fara typo -> RECUNOSCUT', rec.get('REC_EN_VAR_OK', [''])[0] == 'RECUNOSCUT'),
    ('PPT_EN (v3.61): PTDE_P13 in engleza -> VARIANTA cu G15', rec.get('REC_EN_P13', [''])[0] == 'VARIANTA' and 'G15' in rec.get('REC_EN_P13', ['', '', '', ''])[3]),
    ('PPT_EN (v3.61): formular engleza mutat cu 1 rand -> VARIANTA', rec.get('REC_EN_MUTAT', [''])[0] == 'VARIANTA' and int(rec.get('REC_EN_MUTAT', [0, 0, 0])[2]) > 20),
    ('PPT (v3.61): formular germana cu GS/ACR-DE -> RECUNOSCUT', rec.get('REC_DE_ACR', [''])[0] == 'RECUNOSCUT'),
    ('PPT_PTDE (v3.72): formular vechi cu G15=PTDE si C39 (3) -> RECUNOSCUT', rec.get('REC_PTDE_OK', [''])[0] == 'RECUNOSCUT'),
    ('PPT_PTDE (v3.72): formular PTDE cu randuri de tabel inserate -> RECUNOSCUT', rec.get('REC_PTDE_MOBIL', [''])[0] == 'RECUNOSCUT'),
    ('PPT_PTDE (v3.72): PTDE_P13 -> VARIANTA cu G15', rec.get('REC_PTDE_P13', [''])[0] == 'VARIANTA' and 'G15' in rec.get('REC_PTDE_P13', ['', '', '', ''])[3]),
    ('JackR_EP1 (v3.73): foaia Invoice a VO Invoice Request Form -> RECUNOSCUT', rec.get('REC_JR_OK', [''])[0] == 'RECUNOSCUT'),
    ('JackR_EP1 (v3.73): foaia Credit nu e recunoscuta ca Invoice', rec.get('REC_JR_CREDIT', [''])[0] in ('NIMIC', 'VARIANTA')),
    ('JackR_EP1 (v3.73): formularul PPT nu e JackR_EP1', rec.get('REC_JR_PPT', [''])[0] == 'NIMIC'),
    ('ContractsTeam_EP1 (v3.96): formularul Contracts Team -> RECUNOSCUT', rec.get('REC_CT_OK', [''])[0] == 'RECUNOSCUT'),
    ('ContractsTeam_EP1 (v3.96): formularul Contracts Team nu e RECUNOSCUT ca JackR_EP1 (B26 difera)',
     rec.get('REC_CT_CA_JR', [''])[0] == 'VARIANTA'),
    ('ContractsTeam_EP1 (v3.96): formularul JackR_EP1 nu e RECUNOSCUT ca ContractsTeam_EP1',
     rec.get('REC_JR_CA_CT', [''])[0] in ('NIMIC', 'VARIANTA')),
    ('format 0,00', fmt[0:1] == ['1319,20']),
    ('format #.##0,00', fmt[1:2] == ['1.319,20']),
    ('format 0.##', fmt[2:3] == ['1319.2']),
    ('format numar mare', fmt[3:4] == ['4500000001']),
    ('format #,##0.00', fmt[4:5] == ['1,234,567.89']),
    ('format data', fmt[5:7] == ['06.11.2026', '5.3.2026']),
    ('format PARANTEZE / PRIMUL / CIFRE', fmt[7:10] == ['900001', '0060', '4500000001']),
    ('rotunjire 0,995 -> 1,00 ; -12,5', fmt[10:12] == ['1,00', '-12,5']),
    ('potrivire 1319,2 -> 0,##', pot.get('1319,2') == ('1', '0,##')),
    ('potrivire 1.319,20', pot.get('1.319,20') == ('1', '#.##0,00')),
    ('potrivire din paranteze', pot.get('900001') == ('3', 'PARANTEZE')),
    ('potrivire data', pot.get('06.11.2026') == ('1', 'dd.mm.yyyy')),
    ('potrivire primul cuvant', pot.get('0060') == ('3', 'FARA_PARANTEZE') or pot.get('0060') == ('4', 'PRIMUL')),
    ('potrivire fara majuscule', pot.get('zla3') == ('1', '')),
    ('potrivire inceput de text', pot.get('prefix') == ('5', 'STANGA:19')),
    ('potrivire text lipit cu Enter', pot.get('lipit cu Enter') == ('1', '')),
    ('fara potrivire', pot.get('nimic', ('?',))[0] == '0'),
    ('campurile din pasi', alte.get('SUB') == ['Menge [1]/Auftragsart']),
    ('index tabel', alte.get('IDX') == ['2', 'Preis pro ME', '0']),
    ('STANGA:40 taie textul lung (Description)', alte.get('STG', [''])[0:1] == ['Verrechnung Leistung Beispiel - Abwicklu']),
    ('PARANTEZE fara paranteza -> gol (pasul trece la AG-Nr)', alte.get('STG', ['', '?'])[1:2] == ['']),
    ('AG-Nr numeric -> 900001', alte.get('STG', ['', '', ''])[2:3] == ['900001']),
    ('FARA_PO: "PO 12345678" -> 12345678, numar fara exponent, PO:4711, POLAND ramane, alt text ramane',
     alte.get('FPO') == ['12345678', '4500000001', '4711', 'POLAND 12', '1000000001; 700001']),
    ('RAND_NOU_DACA_LIPSESTE: deja in descriere -> nimic (text si numar)', alte.get('RND', [''] * 7)[0:2] == ['', '']),
    ('RAND_NOU_DACA_LIPSESTE: lipseste -> rand nou cu K35', alte.get('RND', [''] * 7)[2:3] == ['/1000000001; 700001']),
    ('RAND_NOU_DACA_LIPSESTE: 12345 nu e gasit in 412345', alte.get('RND', [''] * 7)[3:4] == ['/12345']),
    ('RAND_NOU_DACA_LIPSESTE: "PO 12345678" gasit ca 12345678', alte.get('RND', [''] * 7)[4:5] == ['']),
    ('RAND_NOU_DACA_LIPSESTE: fara text inainte -> doar valoarea; singur -> rand nou', alte.get('RND', [''] * 7)[5:7] == ['PO 12345678', '/PO 12345678']),
    ('DOAR_PO: PO8700000001 -> numar; alt text, POLAND, numar fara PO -> gol; PO-Nr. -> numar',
     alte.get('DPO', [''] * 7)[0:5] == ['8700000001', '', '', '', '4711234']),
    ('FARA_PO: eticheta fara cifre (Kostenstelle) nu e PO -> gol; DOAR_PO gol -> gol', alte.get('DPO', [''] * 11)[5:7] == ['', '']),
    ('DOAR_PO (v3.72): PO in mijlocul textului (E-Mail..., Support / PO...) -> numar; REPORT / PO fara numar -> gol',
     alte.get('DPO', [''] * 11)[7:11] == ['7700012345', '4500123456', '', '']),
    ('LIPSA: gol / doar spatii -> DA; completat (text sau numar) -> gol', alte.get('LIP', [''] * 4)[0:4] == ['DA', 'DA', '', '']),
    ('INLOCUIESTE cu *: ZLA8 SAN -> ZR02 (si cu litere mici); alta valoare -> ZR03; regula exacta inaintea lui *', alte.get('INS', [''] * 5) == ['ZR02', 'ZR03', 'ZR02', 'ZR03', 'SGX']),
    ('FacturiInOrdineaComenzilor: datele S4 (client, apoi comanda) -> facturile in ordinea comenzilor', alte.get('FOC', [''] * 3)[0:1] == ['F01,F02,F03,F04,F05,F06,F07,F13,F14,F15,F16,F17,F08,F09,F10,F11,F12,F19,F20,F21,F22,F24,F25,F18,F23']),
    ('FacturiInOrdineaComenzilor: alt numar de facturi decat comenzi -> gol; comenzi nesortate -> tot dupa comanda', alte.get('FOC', [''] * 3)[1:3] == ['', 'F02,F01']),
    ('PasFolosesteFormular: {F:..} si {CALE_FISIER} da; tranzactie si nume de export nu', [x.lower() for x in alte.get('PFF', [''] * 4)] == ['true', 'true', 'false', 'false']),
    ('ColoanaExport: litera B -> 2; antet SD Doc. -> 3; lipsa -> 0; AA -> 27; variante cu | -> prima gasita', alte.get('COL', [''] * 6) == ['2', '3', '0', '27', '4', '0']),
    ('COD:3: 555 - ... -> 555; Empty, gol, 5555 -> gol; numar 217 -> 217', alte.get('COD', [''] * 8)[0:5] == ['555', '', '', '', '217']),
    ('FARA_COD:3: cod valid -> gol; Empty sau gol -> DA', alte.get('COD', [''] * 8)[5:8] == ['', 'DA', 'DA']),
    ('SCB_PT / FARA_SCB_PT fara context: ca COD:3 / FARA_COD:3', alte.get('SCBPT', [''] * 4)[0:4] == ['555', '', '', 'DA']),
    ('FARA_PARANTEZE: material "F01S7700A3 (MAE)" -> F01S7700A3; fara paranteza -> gol', alte.get('MAT', [''] * 2)[0:2] == ['F01S7700A3', '']),
    ('RAND_NOU_PO: W04 (descriere + Kostenstelle) -> PO pe al treilea rand',
     alte.get('RPO', [''] * 10)[0:1] == ['Leistung Beispiel Q3/Kostenstelle 700001/PO 8700000001']),
    ('RAND_NOU_PO: deja in text ("PO 87...", "PO87..." lipit, doar numarul, "PO-Nr. 87...") -> nimic',
     alte.get('RPO', [''] * 10)[1:4] == ['', '', ''] and alte.get('RPO', [''] * 10)[9:10] == ['']),
    ('RAND_NOU_PO: 8700000001 nu e gasit in 48700000001 -> rand nou',
     alte.get('RPO', [''] * 10)[4:5] == ['/PO 8700000001']),
    ('RAND_NOU_PO: nu e PO (Verrechnungsmodel) sau gol -> nimic; fara text inainte -> doar PO; singur -> rand nou',
     alte.get('RPO', [''] * 12)[5:9] == ['', '', 'PO 8700000001', '/PO 8700000002']),
    ('RAND_NOU_PO (v3.72): PO in mijlocul Vertragsnummer -> rand nou doar daca lipseste',
     alte.get('RPO', [''] * 12)[10:12] == ['/PO 7700012345', '']),
    ('INLOCUIESTE: ZLAW -> ZLA3, ZLA3 ramane, s30 -> SGK (fara majuscule, spatii), a doua regula, SGK ramane',
     alte.get('INL') == ['ZLA3', 'ZLA3', 'SGK', 'SGX', 'SGK']),
    ('adrese: L35, XFD1048576, $K$35 da; nume lungi (Vertragsnummer) nu, fara Overflow; ABCD1, XFE1, A0 nu',
     [x.split(':')[0] for x in alte.get('ADR', [])] == ['True', 'True', 'False', 'False', 'False', 'False', 'False', 'True']
     and alte.get('ADR', [''] * 8)[0] == 'True:35,12' and alte.get('ADR', [''] * 8)[7] == 'True:35,11'),
    ('TextSimplu (pentru campuri legate cu +) si Kostenstelle pe rand nou',
     alte.get('TXS') == ['123456', 'Kostenstelle', '/Kostenstelle 123456']),
    ('INLOCUIESTE Amount in LC (v3.58): GBP -> TAB / CTRL+TAB*2 TAB, EUR / usd -> TAB*2 / TAB*9',
     alte.get('TLC') == ['TAB', 'TAB*2', 'TAB*2', 'CTRL+TAB*2 TAB', 'TAB*9']),
    ('pasii livrati folosesc doar campuri ale formularului' + (' (lipsesc: %s)' % ', '.join(lipsa_livrate) if lipsa_livrate else ''), not lipsa_livrate),
]
rau = [n for n, ok in verificari if not ok]
for n, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + n)
print('Campuri: %d, etichete: %d' % (len(campuri), len(etichete)))
print('TOATE TESTELE AU TRECUT' if not rau else '%d TESTE AU ESUAT' % len(rau))
sys.exit(1 if rau else 0)
