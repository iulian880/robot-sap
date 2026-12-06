Attribute VB_Name = "Ep1Logica"
'
' =====================================================================
'  ROBOT SAP   (C) 2026 Iulian Petcu. Toate drepturile rezervate.
'
'  Marca inregistrata si cod-sursa proprietar. Acest modul si intregul
'  proiect sunt protejate de dreptul de autor. Copierea, distribuirea,
'  publicarea, inchirierea, modificarea, traducerea, decompilarea sau
'  reproducerea, integrala sau partiala, prin orice mijloc, precum si
'  orice folosire fara acordul SCRIS si prealabil al autorului sunt
'  STRICT INTERZISE si se urmaresc civil si penal conform legii.
'  Utilizare permisa doar sub licenta. Vezi fisierul LICENTA.md.
'  Contact pentru licentiere: autorul (Iulian Petcu).
' =====================================================================
Option Explicit

' =====================================================================
'  Ep1Logica - regulile pure ale facturilor Spares din EP1 (v3.48), fara
'  obiecte Excel (testate in LibreOffice: tools/test_ep1_logica.py):
'  - codul de TVA dupa procentul VAT/Net;
'  - textul de corespondenta (FTAO, PO, tabelul de produse);
'  - PO-ul si General Text scrise pe langa campurile lor (subsolul Spares, v3.50);
'  - sumele din text ("<simbol> 1.149,96");
'  - titlul tichetului fara simbolul monedei (numele dosarului);
'  - numele binder-ului final si subdosarul de pe share (an\luna);
'  - formularul intercompany (v3.85): recunoasterea, moneda din formatul sumei, randul
'    din Description-ul tichetului (PO-ul) si clientul;
'  - ContractsTeam_EP1 (v3.97): Account number din Description fata de Account Number din formular.
'  Fara diacritice si fara caractere non-ASCII in sursa: simbolurile se
'  scriu cu ChrW.
' =====================================================================

Private Const TOLERANTA_TVA As Double = 0.5     ' puncte procentuale
Private Const MAX_TABEL As Long = 5             ' peste atatea produse: varianta scurta
Private Const COD_IMPLICIT As String = "INB"     ' randul Industrial ... cand General Text nu e un cod scurt
Private Const ANTET_TABEL As String = "Description       Part no      Quantity     Total"
Private Const RAND_FINAL As String = "Please see the breakdown attached below"
Private Const LUNI As String = "January,February,March,April,May,June,July,August,September,October,November,December"

' Codul de TVA din procentul VAT/Net: 20% -> O3, 23% -> S1, 0% -> "0" (robotul
' intreaba A4 / A0), altceva sau Net <= 0 -> "" (necunoscut: oprire inainte de SAP).
Public Function CodTva(ByVal vat As Double, ByVal net As Double) As String
    Dim pct As Double

    If net <= 0 Then Exit Function
    pct = vat / net * 100
    If Abs(pct - 20) <= TOLERANTA_TVA Then
        CodTva = "O3"
    ElseIf Abs(pct - 23) <= TOLERANTA_TVA Then
        CodTva = "S1"
    ElseIf Abs(pct) <= TOLERANTA_TVA Then
        CodTva = "0"
    End If
End Function

' Textul de corespondenta, randuri despartite cu vbCr. Cu 1..5 produse: antetul
' tabelului si un rand pe produs; peste 5: varianta scurta (tabelul merge ca PDF
' dupa factura, cu Freight si Packing in el). Freight / Packing doar cu valoare.
' desc/part/qty/tot: tablouri cu indicii 1..n.
Public Function TextSpares(ByVal contact As String, ByVal po As String, ByVal generalText As String, _
                           desc As Variant, part As Variant, qty As Variant, tot As Variant, ByVal n As Long, _
                           ByVal freight As Variant, ByVal packing As Variant, ByVal moneda As String) As String
    Dim s As String, i As Long

    s = "FTAO: " & Trim$(contact) & vbCr & "PO: " & Trim$(po) & vbCr & _
        "Industrial " & CodGeneral(generalText) & " boiler spares invoices"
    If n <= MAX_TABEL Then
        If n >= 1 Then
            s = s & vbCr & ANTET_TABEL
            For i = 1 To n
                s = s & vbCr & Strange(Trim$(CStr(desc(i))) & " " & Trim$(CStr(part(i))) & " " & _
                    Trim$(CStr(qty(i)))) & "   " & SumaText(tot(i), moneda)
            Next i
        End If
        If Numar(freight) > 0 Then s = s & vbCr & "Freight   " & SumaText(freight, moneda)
        If Numar(packing) > 0 Then s = s & vbCr & "Packing   " & SumaText(packing, moneda)
    End If
    TextSpares = s & vbCr & RAND_FINAL
End Function

' Textul de corespondenta pentru formularul Chargeable (v3.57): exact 3 randuri
' (fara "Please see the breakdown attached below"):
'   FTAO: <contact>
'   <descriere (Text/Description to be entered on Invoice)>
'   <SAP Text> <SAP Code>
Public Function TextChargeable(ByVal contact As String, ByVal descriere As String, _
                               ByVal sapText As String, ByVal sapCod As String) As String
    Dim desc As String, sap As String

    desc = Trim$(Replace(Replace(descriere, vbCrLf, vbCr), vbLf, vbCr))
    sap = Trim$(sapText)
    sapCod = Trim$(sapCod)
    If Len(sapCod) > 0 Then
        If Len(sap) = 0 Then
            sap = sapCod
        ElseIf InStr(1, sap, sapCod, vbTextCompare) = 0 Then
            sap = sap & " " & sapCod
        End If
    End If
    TextChargeable = "FTAO: " & Trim$(contact) & vbCr & desc & vbCr & sap
End Function

' JackR_EP1 (v3.73, VO Invoice Request Form): textul de corespondenta = Contact Name/Reference No (C19) exact cum
' e, apoi randurile ne-goale din Text/description (C30:C35), cate unul pe rand. Fara FTAO si fara SAP Text.
' randuri: tablou cu indicii 1..n.
Public Function TextJackR(ByVal contact As String, randuri As Variant, ByVal n As Long) As String
    Dim s As String, t As String
    Dim i As Long

    s = Trim$(contact)
    For i = 1 To n
        t = Trim$(Replace(Replace(CStr(randuri(i)), vbCrLf, vbCr), vbLf, vbCr))
        If Len(t) > 0 Then s = s & IIf(Len(s) > 0, vbCr, "") & t
    Next i
    TextJackR = s
End Function

' Caseta Text a liniilor din F-22 (Item 1 si Item 2): "Purchase Order: <nr>" la JackR_EP1, "PO: <nr>" la
' Spares si Chargeable.
Public Function TextPoF22(ByVal jackR As Boolean, ByVal po As String) As String
    If jackR Then
        TextPoF22 = "Purchase Order: " & Trim$(po)
    Else
        TextPoF22 = "PO: " & Trim$(po)
    End If
End Function

' Moneda ca in SAP (3 litere): simbolul lire = GBP, euro = EUR, dolar = USD; un cod de 3 litere ramane (cu
' majuscule). "" = necunoscuta (de ex. textul de exemplu din foaia Credit goala): oprire inainte de SAP.
Public Function CodMoneda(ByVal s As String) As String
    Dim t As String
    Dim i As Long

    t = UCase$(Trim$(Replace(s, ChrW$(160), " ")))
    Select Case t
        Case ChrW$(163), "GBP", ChrW$(163) & " GBP", "GBP " & ChrW$(163)
            CodMoneda = "GBP"
        Case ChrW$(8364), "EUR", ChrW$(8364) & " EUR", "EUR " & ChrW$(8364)
            CodMoneda = "EUR"
        Case "$", "USD", "US$", "$ USD", "USD $"
            CodMoneda = "USD"
        Case Else
            If Len(t) <> 3 Then Exit Function
            For i = 1 To 3
                If Mid$(t, i, 1) < "A" Or Mid$(t, i, 1) > "Z" Then Exit Function
            Next i
            CodMoneda = t
    End Select
End Function

' ContractsTeam_EP1 (v3.96, cererea utilizatorului din 01.12.2026): contul G/L dupa moneda formularului (semnul din
' Net / VAT / Gross): lira (GBP) -> 1222100065, euro (EUR) -> 1222100067. Alta moneda sau "" -> "" (oprire inainte de SAP).
Public Function ContGlContractsTeam(ByVal moneda As String) As String
    Select Case UCase$(Trim$(moneda))
        Case "GBP"
            ContGlContractsTeam = "1222100065"
        Case "EUR"
            ContGlContractsTeam = "1222100067"
    End Select
End Function

' Net + VAT = Gross, cu toleranta de 0.01 (rotunjirile din formular).
Public Function SumeCorecte(ByVal net As Double, ByVal vat As Double, ByVal gross As Double) As Boolean
    SumeCorecte = (Abs(Round(net + vat - gross, 4)) <= 0.01)
End Function

' PO-ul din campul "Text/Description to be entered on Invoice" al formularului Chargeable (v3.57):
'   "4000029786 / Quote 014"                                       -> "4000029786"
'   "INB Chargeable - Quote 014 - TKZ Reset po PO206944"           -> "206944"
'   "Quote 002 - PURCHASE ORDER: NCA2859"                          -> "NCA2859"
'   "INB Chargeable - Quote D Patch Repair - PO 4504277122"        -> "4504277122"
'   "INB Chargeable - 001 - ... - Customer reference TM00369"      -> "TM00369"
' "" = nu exista un PO clar (robotul intreaba utilizatorul inainte de SAP).
Public Function ExtragePoChargeable(ByVal text As String) As String
    Dim s As String, rez As String, prim As String

    s = Strange(Trim$(Replace(Replace(Replace(text, vbCrLf, " "), vbCr, " "), vbLf, " ")))
    s = Strange(Trim$(Replace(s, vbTab, " ")))
    If Len(s) = 0 Then Exit Function

    ' 1. "PURCHASE ORDER..." explicit
    rez = CautaDupaEticheta(s, "purchase order")
    If Len(rez) > 0 Then
        ExtragePoChargeable = rez
        Exit Function
    End If

    ' 2. "PO ..." sau "PO<cifre>" la inceput de cuvant
    rez = CautaPoInText(s)
    If Len(rez) > 0 Then
        ExtragePoChargeable = rez
        Exit Function
    End If

    ' 3. "Customer reference" / "Customer ref" / "Cust ref"
    rez = CautaDupaEticheta(s, "customer reference")
    If Len(rez) = 0 Then rez = CautaDupaEticheta(s, "customer ref")
    If Len(rez) = 0 Then rez = CautaDupaEticheta(s, "cust. ref")
    If Len(rez) = 0 Then rez = CautaDupaEticheta(s, "cust ref")
    If Len(rez) > 0 Then
        ExtragePoChargeable = rez
        Exit Function
    End If

    ' 4. Numar lung (>= 5 cifre) chiar la inceputul textului (de ex. "4000029786 / Quote 014")
    prim = CurataSfarsitToken(TokenLa(s, 1, True))
    If Len(prim) >= 5 And DoarCifre(prim) Then ExtragePoChargeable = prim
End Function

' Cauta primul text ne-gol intr-o zona a formularului Chargeable (v3.57), cand un camp
' (Contact / Text Description / SAP Text) nu a fost scris exact pe celula invatata.
' Opreste scanarea pe randuri daca intalneste alta eticheta in coloana A (r > rStart).
Public Function CautaCampChargeable(v As Variant, ByVal rStart As Long, ByVal rStop As Long, _
                                    ByVal cStart As Long, ByVal cStop As Long, _
                                    ByRef adr As String) As String
    Dim r As Long, c As Long
    Dim t As String

    adr = ""
    For r = rStart To rStop
        If r >= LBound(v, 1) And r <= UBound(v, 1) Then
            If r > rStart And 1 >= LBound(v, 2) And 1 <= UBound(v, 2) Then
                If Not Gol(v(r, 1)) Then Exit For
            End If
            For c = cStart To cStop
                If c >= LBound(v, 2) And c <= UBound(v, 2) Then
                    If Not Gol(v(r, c)) Then
                        t = Trim$(CStr(v(r, c)))
                        If Len(t) > 0 And LCase$(Left$(t, 10)) <> "(nb please" Then
                            CautaCampChargeable = t
                            adr = Chr$(64 + c) & r
                            Exit Function
                        End If
                    End If
                End If
            Next c
        End If
    Next r
End Function

' Suma pentru text: "<simbol> 1.149,96" (mii cu punct, zecimale cu virgula);
' GBP -> lira, EUR -> euro, alta moneda -> codul. "" daca valoarea nu e numar.
Public Function SumaText(ByVal v As Variant, ByVal moneda As String) As String
    Dim c As Double, intreg As Double, zec As Long, cifre As String, grup As String

    If Not EsteNumar(v) Then Exit Function
    c = Int(Abs(CDbl(v)) * 100 + 0.5)
    intreg = Int(c / 100)
    zec = CLng(c - intreg * 100)
    cifre = Format$(intreg, "0")
    Do While Len(cifre) > 3
        grup = "." & Right$(cifre, 3) & grup
        cifre = Left$(cifre, Len(cifre) - 3)
    Loop
    SumaText = Simbol(moneda) & " " & IIf(CDbl(v) < 0, "-", "") & cifre & grup & "," & Format$(zec, "00")
End Function

' Titlul tichetului cu suma fara simbol: "<lira>498.00" -> "498.00 GBP",
' "<euro>592.00" -> "592.00 EUR", "$10.00" -> "10.00 USD". Un simbol fara suma
' dupa el ramane cum e.
Public Function TitluFaraSimbol(ByVal titlu As String) As String
    Dim i As Long, j As Long, k As Long, cod As String, suma As String, rez As String

    i = 1
    Do While i <= Len(titlu)
        cod = CodSimbol(Mid$(titlu, i, 1))
        If Len(cod) > 0 Then
            j = i + 1
            Do While Mid$(titlu, j, 1) = " "
                j = j + 1
            Loop
            k = j
            Do While k <= Len(titlu) And InStr("0123456789.,", Mid$(titlu, k, 1)) > 0
                k = k + 1
            Loop
            suma = Mid$(titlu, j, k - j)
            Do While Len(suma) > 0 And InStr(".,", Right$(suma, 1)) > 0
                suma = Left$(suma, Len(suma) - 1)
                k = k - 1
            Loop
            If Len(suma) > 0 Then
                rez = rez & suma & " " & cod
                i = k
            Else
                rez = rez & Mid$(titlu, i, 1)
                i = i + 1
            End If
        Else
            rez = rez & Mid$(titlu, i, 1)
            i = i + 1
        End If
    Loop
    TitluFaraSimbol = rez
End Function

' Numele binder-ului final: "<document>_<tichet>.pdf"; "" fara numar de document.
Public Function NumeBinderFinal(ByVal doc As String, ByVal tichet As String) As String
    doc = Trim$(Replace(Replace(doc, vbCr, ""), vbLf, ""))
    If Len(doc) = 0 Then Exit Function
    NumeBinderFinal = doc & "_" & Trim$(tichet) & ".pdf"
End Function

' Subdosarul de pe share pentru o data: "2026\11. November" (luni in engleza).
Public Function SubdosarShare(ByVal d As Date) As String
    SubdosarShare = CStr(Year(d)) & "\" & Format$(Month(d), "00") & ". " & Split(LUNI, ",")(Month(d) - 1)
End Function

' Dosarul intercompany fara TVA sta langa radacina 80_3rd Party invoices, pe acelasi share.
' Daca radacina are alt nume, nu ghicim unde se afla 30_FACTURI+REQUESTS.
Public Function DosarShareIntercompany(ByVal baza As String) As String
    Dim p As Long

    baza = Replace(Trim$(baza), "/", "\")
    Do While Right$(baza, 1) = "\"
        baza = Left$(baza, Len(baza) - 1)
    Loop
    p = InStrRev(baza, "\")
    If p = 0 Then Exit Function
    Select Case LCase$(Mid$(baza, p + 1))
        Case "80_3rd party invoices", "30_facturi+requests"
            DosarShareIntercompany = Left$(baza, p) & "30_FACTURI+REQUESTS"
    End Select
End Function

' Tabelul de produse tiparit dupa factura: randurile goale dintre primul si
' ultimul (formule cu 0 pana la Freight). v = valorile coloanelor B..H, cu randul foii ca indice
' (v(r, 1) = Description, v(r, 6) = eticheta din G, v(r, 7) = Totals). Gol = fara Description, fara
' eticheta in G si Totals gol / 0 / eroare. -> "26,27,..." (randurile foii).
Public Function RanduriGoaleTabel(v As Variant, ByVal primul As Long, ByVal ultimul As Long) As String
    Dim r As Long
    Dim s As String

    For r = primul To ultimul
        If Gol(v(r, 1)) And Gol(v(r, 6)) And (Gol(v(r, 7)) Or Numar(v(r, 7)) = 0) Then s = s & "," & r
    Next r
    If Len(s) > 0 Then RanduriGoaleTabel = Mid$(s, 2)
End Function

' PO-ul fara prefix: "PO 93460" -> "93460", "PO: NI45054" -> "NI45054"; un cuvant ca "POLAND" ramane.
Public Function FaraPrefixPo(ByVal s As String) As String
    s = Trim$(s)
    If EstePo(s) Then
        s = Mid$(s, 3)
        Do While Len(s) > 0 And InStr(" :#.-", Left$(s, 1)) > 0
            s = Mid$(s, 2)
        Loop
    End If
    FaraPrefixPo = Trim$(s)
End Function

' Subsolul formularului Spares completat "pe langa" campuri (v3.50): PO-ul sau General Text scrise in alt rand.
' v = valorile foii (indicii = randul si coloana foii), cu celulele invatate ale campurilor golite de apelant;
' se cauta in randurile r1..r2 (fara randul rSarit, al Contact-ului), coloanele c1..c2. Doar campurile goale
' (po / gt) se completeaza: PO = singura celula care incepe cu "PO" (fara prefix), General Text = singurul alt
' text. -> "" sau ce lipseste la PO (zero sau mai multe variante: oprire inainte de SAP); un General Text
' nesigur ramane gol, fara oprire. adrPo / adrGt = de unde s-au luat (pentru Log).
Public Function CautaSubsol(v As Variant, ByVal r1 As Long, ByVal r2 As Long, ByVal c1 As Long, ByVal c2 As Long, _
                            ByVal rSarit As Long, ByRef po As String, ByRef gt As String, _
                            ByRef adrPo As String, ByRef adrGt As String) As String
    Dim r As Long, c As Long, nPo As Long, nText As Long
    Dim t As String, poGasit As String, aPo As String, txtGasit As String, aTxt As String

    adrPo = ""
    adrGt = ""
    For r = r1 To r2
        If r <> rSarit And r >= LBound(v, 1) And r <= UBound(v, 1) Then
            For c = c1 To c2
                If c >= LBound(v, 2) And c <= UBound(v, 2) Then
                    If Not Gol(v(r, c)) Then
                        t = Trim$(CStr(v(r, c)))
                        If EstePo(t) Then
                            nPo = nPo + 1
                            poGasit = FaraPrefixPo(t)
                            aPo = Chr$(64 + c) & r
                        Else
                            nText = nText + 1
                            txtGasit = t
                            aTxt = Chr$(64 + c) & r
                        End If
                    End If
                End If
            Next c
        End If
    Next r
    If Len(Trim$(po)) = 0 Then
        If nPo = 1 Then
            po = poGasit
            adrPo = aPo
        ElseIf nPo = 0 Then
            CautaSubsol = "Purchase Order Number e gol si nu gasesc niciun ""PO ..."" in subsolul formularului"
        Else
            CautaSubsol = "Purchase Order Number e gol si in subsol sunt " & nPo & " texte ""PO ..."": nu stiu care e"
        End If
    End If
    If Len(Trim$(gt)) = 0 And nText = 1 Then
        gt = txtGasit
        adrGt = aTxt
    End If
End Function

' ---------------------------------------------------------------------
'  Intercompany_EP1 (v3.85): HC Central Charge, VO Invoice Request Form fara TVA. Suma in Amount (C24, cu
'  simbolul monedei in formatul celulei), Net / VAT / Gross goale; clientul si PO-ul din Description-ul tichetului.
' ---------------------------------------------------------------------
' Foaia e un formular intercompany: etichetele in coloana B, valorile in C; Amount = numar > 0, iar Net, VAT si
' Gross sunt goale. v = valorile foii (indicii = randul si coloana foii, de la 1).
Public Function FoaieIntercompany(v As Variant, ByVal nR As Long, ByVal nC As Long) As Boolean
    Dim r As Long, rAmount As Long, nGoale As Long

    If nC < 3 Or nR < 1 Then Exit Function
    If nR > 120 Then nR = 120
    For r = 1 To nR
        Select Case LCase$(Trim$(Strange(TextSigur(v(r, 2)))))
            Case "amount"
                If rAmount = 0 Then rAmount = r
            Case "net", "vat", "gross"
                If Not Gol(v(r, 3)) Then Exit Function
                nGoale = nGoale + 1
        End Select
    Next r
    If rAmount = 0 Or nGoale < 3 Then Exit Function
    FoaieIntercompany = (Numar(v(rAmount, 3)) > 0)
End Function

' Moneda din formatul de numar al celulei: """<lira>""#,##0.00;[Red]..." -> GBP, "[$<euro>-x-euro2] #,##0" -> EUR,
' "#,##0.00 ""USD""" -> USD. Doar prima sectiune (pana la ;). "" = formatul nu are moneda (de ex. General).
Public Function MonedaDinFormat(ByVal fmt As String) As String
    Dim i As Long, q As Long
    Dim ch As String, s As String, tag As String
    Dim inGhilimele As Boolean

    i = 1
    Do While i <= Len(fmt)
        ch = Mid$(fmt, i, 1)
        If ch = """" Then
            inGhilimele = Not inGhilimele
        ElseIf inGhilimele Then
            s = s & ch
        ElseIf ch = ";" Then
            Exit Do
        ElseIf ch = "[" Then
            q = InStr(i, fmt, "]")
            If q = 0 Then Exit Do
            tag = Mid$(fmt, i + 1, q - i - 1)
            If Left$(tag, 1) = "$" Then
                tag = Mid$(tag, 2)
                If InStr(tag, "-") > 0 Then tag = Left$(tag, InStr(tag, "-") - 1)
                s = s & " " & tag & " "
            End If
            i = q
        ElseIf ch = "\" Then
            i = i + 1
            s = s & Mid$(fmt, i, 1)
        ElseIf Len(CodSimbol(ch)) > 0 Then
            s = s & ch
        End If
        i = i + 1
    Loop
    MonedaDinFormat = CodMoneda(FaraCifre(s))
End Function

' Moneda din textul afisat al sumei: "<lira>24,078.83" -> GBP, "EUR 1.000,00" -> EUR; "" fara simbol sau cod.
Public Function MonedaDinSuma(ByVal s As String) As String
    s = FaraCifre(s)
    If Len(s) > 0 Then MonedaDinSuma = CodMoneda(s)
End Function

' Randul din Description-ul tichetului pentru formularul cu textul ref din C3 (de ex. "8700000154 SLA HCGB CRM
' Support 2026"): randul care, fara bulina si fara prefixul PO, e acelasi text (spatiile si literele mari/mici nu
' conteaza); altfel singurul rand cu acelasi numar (cel putin 6 cifre). Intoarce randul fara bulina, de ex.
' "PO8700000154 SLA HCGB CRM Support 2026"; "" daca nu e niciunul sau sunt mai multe.
Public Function RandDescriereIc(ByVal descriere As String, ByVal ref As String) As String
    Dim randuri() As String
    Dim i As Long, nExact As Long, nNumar As Long
    Dim t As String, cheie As String, nr As String, exact As String, cuNumar As String

    cheie = CheieRandIc(ref)
    nr = PrimulNumar(ref, 6)
    If Len(cheie) = 0 Then Exit Function
    randuri = Split(Replace(Replace(descriere, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For i = LBound(randuri) To UBound(randuri)
        t = FaraBulina(randuri(i))
        If Len(t) > 0 Then
            If CheieRandIc(t) = cheie Then
                nExact = nExact + 1
                exact = t
            ElseIf Len(nr) > 0 Then
                If PrimulNumar(t, 6) = nr Then
                    nNumar = nNumar + 1
                    cuNumar = t
                End If
            End If
        End If
    Next i
    If nExact = 1 Then
        RandDescriereIc = exact
    ElseIf nExact = 0 And nNumar = 1 Then
        RandDescriereIc = cuNumar
    End If
End Function

' Cate randuri din Description incep (dupa bulina) cu un PO: "PO8700000154 ...", "PO: 8700000155 ...".
Public Function RanduriPoDescriere(ByVal descriere As String) As Long
    Dim randuri() As String
    Dim i As Long

    randuri = Split(Replace(Replace(descriere, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For i = LBound(randuri) To UBound(randuri)
        If Len(PoDinRandIc(randuri(i))) > 0 Then RanduriPoDescriere = RanduriPoDescriere + 1
    Next i
End Function

' PO-ul unui rand din Description: "PO8700000154 SLA HCGB CRM Support 2026" -> "8700000154". Doar un rand care
' incepe (dupa bulina) cu PO si un numar de cel putin 6 cifre; altfel "".
Public Function PoDinRandIc(ByVal rand As String) As String
    Dim t As String, nr As String

    t = FaraBulina(rand)
    If Not EstePo(t) Then Exit Function
    t = FaraPrefixPo(t)
    nr = PrimulNumar(t, 6)
    If Len(nr) > 0 And Left$(t, Len(nr)) = nr Then PoDinRandIc = nr
End Function

' Numarul clientului din Description: "Customer number: 36000001" (si "Customer no", "Customer account",
' "Account number"). "" daca nu e.
Public Function ClientDinDescriere(ByVal descriere As String) As String
    Dim eticheta As Variant
    Dim s As String, nr As String
    Dim p As Long, i As Long

    s = LCase$(Replace(Replace(Replace(descriere, vbCr, " "), vbLf, " "), ChrW(160), " "))
    For Each eticheta In Array("customer number", "customer no", "customer nr", "customer account", "account number", "account no")
        p = InStr(s, CStr(eticheta))
        Do While p > 0
            i = p + Len(CStr(eticheta))
            Do While i <= Len(s) And InStr(" .:#-" & vbTab, Mid$(s, i, 1)) > 0
                i = i + 1
            Loop
            nr = ""
            Do While i <= Len(s) And Mid$(s, i, 1) Like "#"
                nr = nr & Mid$(s, i, 1)
                i = i + 1
            Loop
            If Len(nr) >= 5 Then
                ClientDinDescriere = nr
                Exit Function
            End If
            p = InStr(p + 1, s, CStr(eticheta))
        Loop
    Next eticheta
End Function

' ContractsTeam_EP1 (v3.97): numerele de cont scrise de requester in Description-ul tichetului ("Account no. 31000123",
' "Account number: ...", "Acc No ...", "A/C no ...", "Customer number ..."), fiecare o data (zerourile din fata nu
' conteaza), despartite cu ", ". Numar = cel putin 5 cifre, imediat dupa eticheta. "" daca nu e niciunul.
Public Function ConturiDinDescriere(ByVal descriere As String) As String
    Dim eticheta As Variant
    Dim s As String, nr As String, gasite As String, inainte As String
    Dim p As Long, i As Long

    s = LCase$(Replace(Replace(Replace(Replace(descriere, vbCr, " "), vbLf, " "), vbTab, " "), ChrW(160), " "))
    For Each eticheta In Array("customer number", "customer no", "customer nr", "customer account", "account number", _
                               "account no", "account nr", "account:", "acc no", "acc. no", "acct no", "acct. no", _
                               "a/c no", "a/c")
        p = InStr(s, CStr(eticheta))
        Do While p > 0
            inainte = ""
            If p > 1 Then inainte = Mid$(s, p - 1, 1)
            If Not (inainte Like "[a-z0-9]") Then
                i = p + Len(CStr(eticheta))
                Do While i <= Len(s) And InStr(" .:#-=", Mid$(s, i, 1)) > 0
                    i = i + 1
                Loop
                nr = ""
                Do While i <= Len(s) And Mid$(s, i, 1) Like "#"
                    nr = nr & Mid$(s, i, 1)
                    i = i + 1
                Loop
                If Len(nr) >= 5 Then
                    If InStr("," & gasite & ",", "," & FaraZerouriCont(nr) & ",") = 0 Then
                        gasite = gasite & IIf(Len(gasite) > 0, ",", "") & FaraZerouriCont(nr)
                        ConturiDinDescriere = ConturiDinDescriere & IIf(Len(ConturiDinDescriere) > 0, ", ", "") & nr
                    End If
                End If
            End If
            p = InStr(p + 1, s, CStr(eticheta))
        Loop
    Next eticheta
End Function

' ContractsTeam_EP1 (v3.97): contul din Description (ConturiDinDescriere) fata de Account Number din formular (C8).
' "" = factura merge: fara cont in Description (ramane C8), acelasi cont (zerourile din fata nu conteaza) sau C8 fara
' numar (se ia contul din Description). Altfel motivul opririi: alt cont decat C8 sau mai multe conturi.
Public Function ProblemaContDescriere(ByVal conturi As String, ByVal c8 As String) As String
    Dim nrC8 As String

    conturi = Trim$(conturi)
    If Len(conturi) = 0 Then Exit Function
    If InStr(conturi, ",") > 0 Then
        ProblemaContDescriere = "Description-ul tichetului are mai multe numere de cont (" & conturi & _
                                "): nu stiu pe care sa fac factura."
        Exit Function
    End If
    nrC8 = PrimulNumar(Trim$(c8), 5)
    If Len(nrC8) = 0 Then Exit Function
    If StrComp(FaraZerouriCont(nrC8), FaraZerouriCont(conturi), vbBinaryCompare) <> 0 Then
        ProblemaContDescriere = "Account number din Description-ul tichetului (" & conturi & ") difera de Account Number " & _
                                "din formular (C8: " & Trim$(c8) & ")."
    End If
End Function

' ContractsTeam_EP1 (v3.97): contul cu care se face factura cand ProblemaContDescriere e "": numarul din C8, iar fara
' el contul din Description. "" daca nu e niciunul (C8 ramane cum e).
Public Function ContPentruFactura(ByVal conturi As String, ByVal c8 As String) As String
    ContPentruFactura = PrimulNumar(Trim$(c8), 5)
    If Len(ContPentruFactura) = 0 And InStr(conturi, ",") = 0 Then ContPentruFactura = Trim$(conturi)
End Function

' Textul din C3 cu numarul facturii in dreapta: "8700000154 SLA HCGB CRM Support 2026" -> "... 2026   1940000001".
' Daca numarul e deja acolo, textul ramane.
Public Function TextC3CuFactura(ByVal existent As String, ByVal doc As String) As String
    existent = Trim$(existent)
    doc = Trim$(doc)
    If Len(doc) = 0 Or InStr(existent, doc) > 0 Then
        TextC3CuFactura = existent
    ElseIf Len(existent) = 0 Then
        TextC3CuFactura = doc
    Else
        TextC3CuFactura = existent & "   " & doc
    End If
End Function

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' Textul unei valori din foaie ("" pentru gol sau eroare).
Private Function TextSigur(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    TextSigur = CStr(v)
End Function

' Fara cifre, separatori de suma, semne si paranteze: ce ramane e simbolul sau codul monedei.
Private Function FaraCifre(ByVal s As String) As String
    Dim i As Long
    Dim ch As String, r As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("0123456789.,-+()' " & vbTab & ChrW(160), ch) = 0 Then r = r & ch
    Next i
    FaraCifre = r
End Function

' Randul fara bulina de lista ("-", "*", bulina rotunda, punct median) si fara spatii la capete.
Private Function FaraBulina(ByVal s As String) As String
    Dim ch As String

    s = Trim$(Replace(Replace(s, vbTab, " "), ChrW(160), " "))
    Do While Len(s) > 0
        ch = Left$(s, 1)
        If ch = "-" Or ch = "*" Or ch = ChrW(8226) Or ch = ChrW(183) Or ch = ChrW(9679) Or ch = ChrW(9702) Or ch = ChrW(8211) Then
            s = Trim$(Mid$(s, 2))
        Else
            Exit Do
        End If
    Loop
    FaraBulina = s
End Function

' Cheia de comparare a unui rand: fara bulina, fara prefixul PO, litere mici, spatiile stranse.
Private Function CheieRandIc(ByVal s As String) As String
    s = FaraBulina(s)
    If EstePo(s) Then s = FaraPrefixPo(s)
    CheieRandIc = LCase$(Strange(s))
End Function

' Primul sir de cel putin minCifre cifre din s ("" daca nu e).
' Numarul fara zerourile din fata ("0031000123" -> "31000123"; "0" ramane "0").
Private Function FaraZerouriCont(ByVal s As String) As String
    s = Trim$(s)
    Do While Len(s) > 1 And Left$(s, 1) = "0"
        s = Mid$(s, 2)
    Loop
    FaraZerouriCont = s
End Function

Private Function PrimulNumar(ByVal s As String, ByVal minCifre As Long) As String
    Dim i As Long
    Dim nr As String

    For i = 1 To Len(s) + 1
        If i <= Len(s) And Mid$(s, i, 1) Like "#" Then
            nr = nr & Mid$(s, i, 1)
        Else
            If Len(nr) >= minCifre Then
                PrimulNumar = nr
                Exit Function
            End If
            nr = ""
        End If
    Next i
End Function

Private Function Simbol(ByVal moneda As String) As String
    Select Case UCase$(Trim$(moneda))
        Case "GBP": Simbol = ChrW(163)
        Case "EUR": Simbol = ChrW(8364)
        Case Else: Simbol = UCase$(Trim$(moneda))
    End Select
End Function

Private Function CodSimbol(ByVal c As String) As String
    Select Case AscW(c)
        Case 163: CodSimbol = "GBP"
        Case 8364: CodSimbol = "EUR"
        Case 36: CodSimbol = "USD"
    End Select
End Function

Private Function EsteNumar(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
    End If
    EsteNumar = IsNumeric(v)
End Function

Private Function Numar(ByVal v As Variant) As Double
    If EsteNumar(v) Then Numar = CDbl(v)
End Function

' General Text in randul "Industrial ... boiler spares invoices" doar cand e un cod scurt (2-6 litere, de ex. INB);
' o descriere sau nimic -> INB (ca in procedura).
Private Function CodGeneral(ByVal gt As String) As String
    Dim i As Long

    gt = Trim$(gt)
    CodGeneral = COD_IMPLICIT
    If Len(gt) < 2 Or Len(gt) > 6 Then Exit Function
    For i = 1 To Len(gt)
        If Not (Mid$(gt, i, 1) Like "[A-Za-z]") Then Exit Function
    Next i
    CodGeneral = gt
End Function

' "PO" la inceput, urmat de altceva decat o litera si de ceva dupa el.
Private Function EstePo(ByVal s As String) As Boolean
    s = Trim$(s)
    If Len(s) < 3 Then Exit Function
    If UCase$(Left$(s, 2)) <> "PO" Then Exit Function
    If Mid$(s, 3, 1) Like "[A-Za-z]" Then Exit Function
    EstePo = (Len(Trim$(Replace(Replace(Replace(Replace(Mid$(s, 3), ":", ""), "#", ""), ".", ""), "-", ""))) > 0)
End Function

Private Function Gol(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        Gol = True
    Else
        Gol = (Len(Trim$(CStr(v))) = 0)
    End If
End Function

Private Function Strange(ByVal s As String) As String
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Strange = s
End Function

' Cauta un cod/numar imediat dupa o eticheta (de ex. "purchase order", "customer reference").
Private Function CautaDupaEticheta(ByVal s As String, ByVal eticheta As String) As String
    Dim mic As String, tok As String
    Dim pos As Long, j As Long, start As Long

    mic = LCase$(s)
    start = 1
    Do
        pos = InStr(start, mic, eticheta)
        If pos = 0 Then Exit Function
        j = pos + Len(eticheta)
        If MargineStanga(s, pos) And MargineDreapta(s, j) Then
            j = SariSeparatori(s, j)
            j = SariCuvantOptional(s, j, "number")
            j = SariCuvantOptional(s, j, "no")
            j = SariCuvantOptional(s, j, "nr")
            j = SariSeparatori(s, j)
            tok = FaraPrefixPo(CurataSfarsitToken(TokenLa(s, j, False)))
            If Len(tok) > 0 And AreCifra(tok) Then
                CautaDupaEticheta = tok
                Exit Function
            End If
        End If
        start = pos + Len(eticheta)
    Loop
End Function

' Cauta "PO ..." sau "PO<cifre>" la inceput de cuvant in text ("po PO206944" -> "206944").
Private Function CautaPoInText(ByVal s As String) As String
    Dim mic As String, ch As String, tok As String
    Dim pos As Long, j As Long, start As Long

    mic = LCase$(s)
    start = 1
    Do
        pos = InStr(start, mic, "po")
        If pos = 0 Or pos + 2 > Len(s) Then Exit Function
        If MargineStanga(s, pos) Then
            ch = Mid$(s, pos + 2, 1)
            If ch >= "0" And ch <= "9" Then
                tok = FaraPrefixPo(CurataSfarsitToken(TokenLa(s, pos, False)))
                If Len(tok) > 0 And AreCifra(tok) Then
                    CautaPoInText = tok
                    Exit Function
                End If
            ElseIf InStr(" :#.-/", ch) > 0 Then
                j = SariSeparatori(s, pos + 2)
                j = SariCuvantOptional(s, j, "number")
                j = SariCuvantOptional(s, j, "no")
                j = SariCuvantOptional(s, j, "nr")
                j = SariSeparatori(s, j)
                tok = FaraPrefixPo(CurataSfarsitToken(TokenLa(s, j, False)))
                If Len(tok) > 0 And AreCifra(tok) Then
                    CautaPoInText = tok
                    Exit Function
                End If
            End If
        End If
        start = pos + 2
    Loop
End Function

Private Function MargineStanga(ByVal s As String, ByVal pos As Long) As Boolean
    If pos <= 1 Then
        MargineStanga = True
    Else
        MargineStanga = Not EsteLiteraSauCifra(Mid$(s, pos - 1, 1))
    End If
End Function

Private Function MargineDreapta(ByVal s As String, ByVal pos As Long) As Boolean
    If pos > Len(s) Then
        MargineDreapta = True
    Else
        MargineDreapta = Not EsteLiteraSauCifra(Mid$(s, pos, 1))
    End If
End Function

Private Function SariSeparatori(ByVal s As String, ByVal pos As Long) As Long
    Do While pos <= Len(s)
        If InStr(" :#.-/", Mid$(s, pos, 1)) = 0 Then Exit Do
        pos = pos + 1
    Loop
    SariSeparatori = pos
End Function

Private Function SariCuvantOptional(ByVal s As String, ByVal pos As Long, ByVal cuvant As String) As Long
    Dim k As Long

    SariCuvantOptional = pos
    k = pos + Len(cuvant)
    If k - 1 > Len(s) Then Exit Function
    If StrComp(Mid$(s, pos, Len(cuvant)), cuvant, vbTextCompare) <> 0 Then Exit Function
    If k <= Len(s) Then
        If EsteLiteraSauCifra(Mid$(s, k, 1)) Then Exit Function
    End If
    SariCuvantOptional = k
End Function

Private Function TokenLa(ByVal s As String, ByVal pos As Long, ByVal opresteLaSlashSiCratima As Boolean) As String
    Dim j As Long, ch As String

    If pos < 1 Or pos > Len(s) Then Exit Function
    j = pos
    Do While j <= Len(s)
        ch = Mid$(s, j, 1)
        If ch = " " Or ch = "," Or ch = ";" Or ch = ")" Or ch = "]" Then Exit Do
        If opresteLaSlashSiCratima And (ch = "/" Or ch = "-") Then Exit Do
        j = j + 1
    Loop
    TokenLa = Mid$(s, pos, j - pos)
End Function

Private Function CurataSfarsitToken(ByVal tok As String) As String
    tok = Trim$(tok)
    Do While Len(tok) > 0
        If InStr(".,;:)]/-", Right$(tok, 1)) = 0 Then Exit Do
        tok = Left$(tok, Len(tok) - 1)
    Loop
    CurataSfarsitToken = tok
End Function

Private Function EsteLiteraSauCifra(ByVal ch As String) As Boolean
    EsteLiteraSauCifra = (ch Like "[A-Za-z0-9]")
End Function

Private Function AreCifra(ByVal s As String) As Boolean
    Dim i As Long

    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "0" And Mid$(s, i, 1) <= "9" Then
            AreCifra = True
            Exit Function
        End If
    Next i
End Function

Private Function DoarCifre(ByVal s As String) As Boolean
    Dim i As Long

    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    DoarCifre = True
End Function

' v4.05: Config MailFacturaMin -> minutele de asteptare a mailului cu factura (gol, text, 0 sau peste 240 = 10).
Public Function MinuteMailFactura(ByVal text As String) As Long
    Dim n As Long

    n = CLng(Val(Replace(Trim$(text), ",", ".")))
    If n <= 0 Or n > 240 Then n = 10
    MinuteMailFactura = n
End Function

' v4.05: pasii care pot ramane pentru mai tarziu, cand tichetul asteapta mailul facturii (FACTURA_MAIL amanat): fara SAP,
' doar mailul, binder-ul, atasarea si inchiderea tichetului.
Public Function PasDupaMailAmanabil(ByVal actiune As String) As Boolean
    Select Case UCase$(Trim$(actiune))
        Case "FACTURA_MAIL", "FORMULAR_URMATOR", "BINDER_FINAL", "TICHET_INCHIDE"
            PasDupaMailAmanabil = True
    End Select
End Function

' v4.05: randul din Log / raport pentru tichetele care asteapta mailul: "AFC1 (factura 1800000001, pana la 10:42)".
Public Function TextAmanat(ByVal tichet As String, ByVal factura As String, ByVal limita As Date) As String
    TextAmanat = tichet & " (factura " & IIf(Len(factura) > 0, factura, "?") & ", pana la " & Format$(limita, "hh:mm") & ")"     ' hh:mm (nu hh:nn): la fel si in LibreOffice
End Function
