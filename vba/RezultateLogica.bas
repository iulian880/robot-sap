Attribute VB_Name = "RezultateLogica"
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
'  RezultateLogica - rezumatul pe fisier din foaia Rezultate, DOAR logica
'  pura (testat in LibreOffice: tools/test_rezultate.py). Foaia o scrie Foi.
' =====================================================================

' Coloanele randurilor din Rezultate (ca in Foi): Ora | Sistem | Fisier | Tip | Numar / mesaj
Private Const C_ORA As Long = 1
Private Const C_SISTEM As Long = 2
Private Const C_FISIER As Long = 3
Private Const C_TIP As Long = 4
Private Const C_NUMAR As Long = 5
Private Const C_TICHET As Long = 6

' Coloanele rezumatului (v3.35)
Public Const FARA_TICHET As String = "Fara tichet"
Public Const COMANDA_CONFIRMATA As String = "COMANDA CONFIRMATA"
Public Const RZ_NR_COL As Long = 9
' v3.78: randul raportului pentru un tichet oprit inainte de SAP de aprobarea ServiceNow ("AFC... -> ServiceNow: ...")
Public Const MARCAJ_APROBARE_SN As String = " -> ServiceNow: "
Public Const RZ_COLOANE_FOAIE As Long = 8

' ---------------------------------------------------------------------
'  Un rand pe tichet sau, fara tichet, pe calea completa. In jurnalele vechi
'  coloana 6 lipseste: randurile mostenesc ultimul marcaj TICHET de pe calea lor.
'  Iesire: fisier, tichet, numere facturi, sistem, comenzi, facturi, avertismente,
'  ultima activitate, inchis. Panoul poate cere doar grupul selectat.
' ---------------------------------------------------------------------
Public Function RezumatPeFisier(ByRef v As Variant, ByVal maxRanduri As Long, _
                                Optional ByVal caleSelectata As String = "", Optional ByVal tichetSelectat As String = "") As Variant
    Dim fis() As String, tichet() As String, facturi() As String, sistem() As String
    Dim nCom() As Long, nFac() As Long, nVer() As Long
    Dim ultima() As Variant, ord() As Long
    Dim active As New Collection, grupuri As New Collection
    Dim n As Long, r As Long, k As Long, i As Long, j As Long, m As Long, limita As Long
    Dim f As String, tip As String, numar As String, cheie As String, cale As String
    Dim iesire As Variant, moment As Variant
    Dim ultimRand() As Long, inchis() As Boolean, selectat As Long
    Dim proprietar As String

    RezumatPeFisier = Empty
    If Not IsArray(v) Then Exit Function
    limita = UBound(v, 1) - LBound(v, 1) + 1
    ReDim fis(1 To limita), tichet(1 To limita), facturi(1 To limita), sistem(1 To limita)
    ReDim nCom(1 To limita), nFac(1 To limita), nVer(1 To limita), ultima(1 To limita), ultimRand(1 To limita), inchis(1 To limita)
    For r = LBound(v, 1) To UBound(v, 1)
        f = Trim$(CStr(v(r, C_FISIER)))
        If Len(f) > 0 Then
            cale = "F" & LCase$(f)
            tip = UCase$(Trim$(CStr(v(r, C_TIP))))
            numar = Trim$(CStr(v(r, C_NUMAR)))
            proprietar = ""
            If UBound(v, 2) >= C_TICHET Then proprietar = Trim$(CStr(v(r, C_TICHET)))
            If tip = "TICHET" Or tip = "TICHET INCHIS" Then proprietar = numar
            cheie = cale
            k = 0
            If Len(proprietar) = 0 Then
                k = IndexGrup(active, cale)
                If k > 0 Then
                    If inchis(k) And tip <> "DE VERIFICAT" Then
                        active.Remove cale
                        k = 0
                    End If
                End If
            ElseIf proprietar <> FARA_TICHET Then
                cheie = "T" & UCase$(proprietar)
            End If
            If k = 0 Then
                k = IndexGrup(grupuri, cheie)
                If k = 0 Then
                    n = n + 1
                    k = n
                    grupuri.Add k, cheie
                End If
            End If
            If tip = "TICHET" And Len(numar) > 0 Then
                If IndexGrup(active, cale) > 0 Then active.Remove cale
                active.Add k, cale
                inchis(k) = False
            ElseIf tip = "TICHET INCHIS" Then
                inchis(k) = True
            End If
            If Len(proprietar) > 0 And proprietar <> FARA_TICHET Then tichet(k) = proprietar
            If StrComp(caleSelectata, f, vbTextCompare) = 0 Then selectat = k
            fis(k) = f
            ultimRand(k) = r
            If tip = "COMANDA" Then
                nCom(k) = nCom(k) + 1
            ElseIf tip = "FACTURA" Then
                nFac(k) = nFac(k) + 1
                If Len(facturi(k)) > 0 Then facturi(k) = facturi(k) & ", "
                facturi(k) = facturi(k) & numar
            ElseIf tip = "DE VERIFICAT" Then
                nVer(k) = nVer(k) + 1
            End If
            If Len(Trim$(CStr(v(r, C_SISTEM)))) > 0 Then sistem(k) = Trim$(CStr(v(r, C_SISTEM)))
            moment = DataDinValoare(v(r, C_ORA))
            If Not IsEmpty(moment) Then
                If DataSort(moment) >= DataSort(ultima(k)) Then ultima(k) = moment
            End If
        End If
    Next r
    If n = 0 Then Exit Function

    ' cel mai recent sus
    m = n
    If maxRanduri > 0 And m > maxRanduri Then m = maxRanduri
    ReDim ord(1 To m + 1)
    If Len(tichetSelectat) > 0 Or Len(caleSelectata) > 0 Then
        If Len(tichetSelectat) > 0 Then selectat = IndexGrup(grupuri, "T" & UCase$(tichetSelectat))
        If selectat = 0 Then Exit Function
        ord(1) = selectat
        m = 1
    Else
        For i = 1 To n
            j = i
            If j > m Then j = m + 1
            Do While j > 1
                k = ord(j - 1)
                If DataSort(ultima(k)) > DataSort(ultima(i)) Then Exit Do
                If DataSort(ultima(k)) = DataSort(ultima(i)) And ultimRand(k) > ultimRand(i) Then Exit Do
                ord(j) = k
                j = j - 1
            Loop
            ord(j) = i
        Next i
    End If
    ReDim iesire(1 To m, 1 To RZ_NR_COL)
    For i = 1 To m
        k = ord(i)
        iesire(i, 1) = Mid$(fis(k), InStrRev(fis(k), "\") + 1)
        iesire(i, 2) = tichet(k)
        iesire(i, 3) = facturi(k)
        iesire(i, 4) = sistem(k)
        iesire(i, 5) = nCom(k)
        iesire(i, 6) = nFac(k)
        iesire(i, 7) = nVer(k)
        iesire(i, 8) = ultima(k)
        iesire(i, 9) = inchis(k)
    Next i
    RezumatPeFisier = iesire
End Function

' Datele tichetului apar langa prima factura. Restul facturilor au randuri proprii.
Public Function RanduriRezumat(ByRef rezumat As Variant, ByVal acum As Date) As Variant
    Dim foaie() As Variant, numere As Variant
    Dim facturi() As String
    Dim r As Long, n As Long, nRanduri As Long, randRez As Long, i As Long

    If Not IsArray(rezumat) Then Exit Function
    n = UBound(rezumat, 1)
    ReDim facturi(1 To n)
    For r = 1 To n
        facturi(r) = FacturiPeRanduri(CStr(rezumat(r, 3)))
        nRanduri = nRanduri + 1
        If Len(facturi(r)) > 0 Then nRanduri = nRanduri + UBound(Split(facturi(r), vbCrLf))
    Next r
    ReDim foaie(1 To nRanduri, 1 To RZ_COLOANE_FOAIE)
    randRez = 1
    For r = 1 To n
        foaie(randRez, 1) = rezumat(r, 2)
        If CBool(rezumat(r, 9)) Then foaie(randRez, 1) = rezumat(r, 2) & " " & ChrW(10004)
        foaie(randRez, 2) = rezumat(r, 1)
        foaie(randRez, 4) = MomentScurt(rezumat(r, 8), acum)
        foaie(randRez, 5) = rezumat(r, 4)
        foaie(randRez, 6) = rezumat(r, 5)
        foaie(randRez, 7) = rezumat(r, 6)
        If CLng(rezumat(r, 7)) > 0 Then foaie(randRez, 8) = CStr(rezumat(r, 7))
        If Len(facturi(r)) > 0 Then
            numere = Split(facturi(r), vbCrLf)
            For i = LBound(numere) To UBound(numere)
                foaie(randRez, 3) = numere(i)
                randRez = randRez + 1
            Next i
        Else
            randRez = randRez + 1
        End If
    Next r
    RanduriRezumat = foaie
End Function

' Preluarea formularului leaga jurnalul de tichet. Confirmarea vine din SAP.
Public Function TichetProcesat(ByRef v As Variant, ByVal tichet As String) As Boolean
    Dim active As New Collection
    Dim r As Long, i As Long
    Dim cale As String, tip As String, numar As String, proprietar As String, sistem As String

    If Not IsArray(v) Or Len(tichet) = 0 Then Exit Function
    For r = LBound(v, 1) To UBound(v, 1)
        cale = "F" & LCase$(Trim$(CStr(v(r, C_FISIER))))
        tip = UCase$(Trim$(CStr(v(r, C_TIP))))
        numar = Trim$(CStr(v(r, C_NUMAR)))
        proprietar = ""
        If UBound(v, 2) >= C_TICHET Then proprietar = Trim$(CStr(v(r, C_TICHET)))
        If tip = "TICHET" Or tip = "TICHET INCHIS" Then proprietar = numar
        If tip = "TICHET" And Len(proprietar) > 0 Then
            If IndexGrup(active, cale) > 0 Then active.Remove cale
            active.Add r, cale
        ElseIf Len(proprietar) = 0 Then
            i = IndexGrup(active, cale)
            If i > 0 Then proprietar = Trim$(CStr(v(i, C_NUMAR)))
        End If
        If StrComp(proprietar, tichet, vbTextCompare) = 0 Then
            sistem = UCase$(Trim$(CStr(v(r, C_SISTEM))))
            Select Case tip
                Case "TICHET INCHIS"
                    TichetProcesat = True
                Case COMANDA_CONFIRMATA
                    TichetProcesat = (sistem <> "EP1")
                Case "COMANDA", "FACTURA"
                    If NumarSapValid(numar) Then
                        TichetProcesat = (sistem <> "EP1" Or tip = "FACTURA")
                    End If
            End Select
            If TichetProcesat Then Exit Function
        End If
        If tip = "TICHET INCHIS" Or proprietar = FARA_TICHET Then
            If IndexGrup(active, cale) > 0 Then active.Remove cale
        End If
    Next r
End Function

Private Function NumarSapValid(ByVal numar As String) As Boolean
    NumarSapValid = Len(numar) >= 4 And Not (numar Like "*[!0-9]*")
End Function

Private Function IndexGrup(ByVal grupuri As Collection, ByVal cheie As String) As Long
    On Error Resume Next
    IndexGrup = 0
    IndexGrup = grupuri.Item(cheie)
End Function

Private Function DataSort(ByVal d As Variant) As Double
    If IsDate(d) Then DataSort = CDbl(CDate(d))
End Function

' ---------------------------------------------------------------------
'  "Continua de la pasul" (v3.36): ce stia rularea intrerupta.
'  UltimulFisier = fisierul ultimului rand cu fisier (rularea cea mai noua).
'  StareContinuare = Array(tichet, comenzi, facturi) pentru fisierul cale:
'   ultimul TICHET al fisierului si comenzile / facturile scrise DUPA el
'   (fara tichet: ale ultimei rulari, de la comenzile de dupa ultimele facturi), despartite prin vbCrLf, ca in Flux.
'   Un tichet urmat de randul TICHET INCHIS (acelasi numar) nu se mai intoarce.
' ---------------------------------------------------------------------
Public Function UltimulFisier(ByRef v As Variant) As String
    Dim r As Long

    UltimulFisier = ""
    If Not IsArray(v) Then Exit Function
    For r = UBound(v, 1) To LBound(v, 1) Step -1
        If Len(Trim$(CStr(v(r, C_FISIER)))) > 0 Then
            UltimulFisier = Trim$(CStr(v(r, C_FISIER)))
            Exit Function
        End If
    Next r
End Function

Public Function StareContinuare(ByRef v As Variant, ByVal cale As String) As Variant
    Dim r As Long, start As Long
    Dim tichet As String, comenzi As String, facturi As String
    Dim tip As String, numar As String
    Dim grupNou As Boolean, inchis As Boolean
    Dim proprietar As String, ultimProprietar As String

    StareContinuare = Array("", "", "")
    If Not IsArray(v) Then Exit Function
    cale = Trim$(cale)
    start = LBound(v, 1)
    grupNou = True
    For r = LBound(v, 1) To UBound(v, 1)
        If StrComp(Trim$(CStr(v(r, C_FISIER))), cale, vbTextCompare) = 0 Then
            tip = UCase$(Trim$(CStr(v(r, C_TIP))))
            proprietar = ""
            If UBound(v, 2) >= C_TICHET Then
                proprietar = Trim$(CStr(v(r, C_TICHET)))
                If Len(proprietar) > 0 And StrComp(proprietar, ultimProprietar, vbTextCompare) <> 0 Then
                    If Not (proprietar = FARA_TICHET And Len(tichet) = 0) Then start = r
                    tichet = proprietar
                    If proprietar = FARA_TICHET Then tichet = ""
                    grupNou = True
                    inchis = False
                    ultimProprietar = proprietar
                End If
            End If
            If inchis And Len(proprietar) = 0 And (tip = "COMANDA" Or tip = "FACTURA") Then
                tichet = ""
                ultimProprietar = ""
                inchis = False
                start = r
                grupNou = True
            End If
            If tip = "FACTURA" Then
                grupNou = True
            ElseIf tip = "COMANDA" And grupNou And Len(tichet) = 0 Then
                ' comenzile unei rulari noi (dupa facturile celei vechi): rularea cea mai noua incepe aici
                start = r
                grupNou = False
            End If
            If tip = "TICHET" And Len(Trim$(CStr(v(r, C_NUMAR)))) > 0 Then
                tichet = Trim$(CStr(v(r, C_NUMAR)))
                ultimProprietar = tichet
                start = r
                inchis = False
                grupNou = True
            ElseIf tip = "TICHET INCHIS" Then
                ' inchis deja (TICHET_INCHIDE reusit): nu se mai inchide o data
                If StrComp(Trim$(CStr(v(r, C_NUMAR))), tichet, vbTextCompare) = 0 Then inchis = True
            End If
        End If
    Next r
    For r = start To UBound(v, 1)
        If StrComp(Trim$(CStr(v(r, C_FISIER))), cale, vbTextCompare) = 0 Then
            tip = UCase$(Trim$(CStr(v(r, C_TIP))))
            numar = Trim$(CStr(v(r, C_NUMAR)))
            If Len(numar) > 0 Then
                If tip = "COMANDA" Then
                    comenzi = comenzi & IIf(Len(comenzi) > 0, vbCrLf, "") & numar
                ElseIf tip = "FACTURA" Then
                    If StrComp(Trim$(CStr(v(r, C_SISTEM))), "EP1", vbTextCompare) <> 0 Or NumarSapValid(numar) Then
                        facturi = facturi & IIf(Len(facturi) > 0, vbCrLf, "") & numar
                    End If
                End If
            End If
        End If
    Next r
    If inchis Then tichet = ""
    StareContinuare = Array(tichet, comenzi, facturi)
End Function

' ---------------------------------------------------------------------
'  Foaia Rezultate cu vederile Rezumat / Jurnal (v3.43)
' ---------------------------------------------------------------------

' Cate randuri DE VERIFICAT au ora in ultimele "zile" zile pana la "acum" (eticheta de pe foaie).
Public Function DeVerificatRecente(ByRef v As Variant, ByVal zile As Long, ByVal acum As Date) As Long
    Dim r As Long
    Dim d As Variant

    DeVerificatRecente = 0
    If Not IsArray(v) Then Exit Function
    For r = LBound(v, 1) To UBound(v, 1)
        If UCase$(Trim$(CStr(v(r, C_TIP)))) = "DE VERIFICAT" Then
            d = DataDinValoare(v(r, C_ORA))
            If Not IsEmpty(d) Then
                If CDbl(d) >= CDbl(acum) - zile Then DeVerificatRecente = DeVerificatRecente + 1
            End If
        End If
    Next r
End Function

' "azi 11:20", "ieri 09:05", altfel "dd.mm.yyyy hh:nn"; "" daca nu e o data.
Public Function MomentScurt(ByVal moment As Variant, ByVal acum As Date) As String
    Dim d As Variant

    MomentScurt = ""
    d = DataDinValoare(moment)
    If IsEmpty(d) Then Exit Function
    If Int(CDbl(d)) = Int(CDbl(acum)) Then
        MomentScurt = "azi " & Format$(d, "hh:mm")
    ElseIf Int(CDbl(d)) = Int(CDbl(acum)) - 1 Then
        MomentScurt = "ieri " & Format$(d, "hh:mm")
    Else
        MomentScurt = Format$(d, "dd.mm.yyyy hh:mm")
    End If
End Function

' Lista de facturi din rezumat -> cate una pe rand (unite cu vbCrLf), fara spatii si fara goluri.
Public Function FacturiPeRanduri(ByVal facturi As String) As String
    Dim p As Variant
    Dim i As Long
    Dim t As String, rez As String

    FacturiPeRanduri = ""
    If Len(Trim$(facturi)) = 0 Then Exit Function
    facturi = Replace(Replace(facturi, Chr$(13), ","), Chr$(10), ",")
    p = Split(facturi, ",")
    For i = LBound(p) To UBound(p)
        t = Trim$(CStr(p(i)))
        If Len(t) > 0 Then
            If Len(rez) > 0 Then rez = rez & vbCrLf
            rez = rez & t
        End If
    Next i
    FacturiPeRanduri = rez
End Function

' Contoarele de azi pentru randul de context: Array(comenzi, facturi, de verificat) cu ora in ziua lui "acum"
' (si ora scrisa ca text; o valoare care nu e data nu se numara).
Public Function ContoareAzi(ByRef v As Variant, ByVal acum As Date) As Variant
    Dim r As Long, c As Long, f As Long, dv As Long
    Dim d As Variant
    Dim tip As String

    If IsArray(v) Then
        For r = LBound(v, 1) To UBound(v, 1)
            d = DataDinValoare(v(r, C_ORA))
            If Not IsEmpty(d) Then
                If Int(CDbl(d)) = Int(CDbl(acum)) Then
                    tip = UCase$(Trim$(CStr(v(r, C_TIP))))
                    If tip = "COMANDA" Then c = c + 1
                    If tip = "FACTURA" Then f = f + 1
                    If tip = "DE VERIFICAT" Then dv = dv + 1
                End If
            End If
        Next r
    End If
    ContoareAzi = Array(c, f, dv)
End Function

' O data din celula: valoare de tip data, sau text "dd.mm.yyyy[ hh:mm[:ss]]" (citit aici, nu dupa setarile regionale);
' Empty daca nu e o data.
Private Function DataDinValoare(ByVal x As Variant) As Variant
    Dim s As String, z As String, o As String
    Dim p As Variant, h As Variant
    Dim k As Long, sec As Long
    Dim data As Date

    DataDinValoare = Empty
    If IsEmpty(x) Or IsNull(x) Or IsError(x) Then Exit Function
    If VarType(x) = vbDate Then
        DataDinValoare = CDate(x)
        Exit Function
    End If
    If VarType(x) <> vbString Then Exit Function
    s = Trim$(x)
    k = InStr(s, " ")
    If k > 0 Then
        z = Left$(s, k - 1)
        o = Trim$(Mid$(s, k + 1))
    Else
        z = s
    End If
    p = Split(z, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not CifreData(p(0), 2) Or Not CifreData(p(1), 2) Or Not CifreData(p(2), 4) Then Exit Function
    If Len(p(2)) <> 4 Or CLng(p(2)) < 100 Then Exit Function
    If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(0)) < 1 Or CLng(p(0)) > 31 Then Exit Function
    data = DateSerial(CLng(p(2)), CLng(p(1)), CLng(p(0)))
    If Day(data) <> CLng(p(0)) Then Exit Function
    If Len(o) > 0 Then
        h = Split(o, ":")
        If UBound(h) < 1 Or UBound(h) > 2 Then Exit Function
        If Not CifreData(h(0), 2) Or Not CifreData(h(1), 2) Then Exit Function
        If UBound(h) = 2 Then
            If Not CifreData(h(2), 2) Then Exit Function
            sec = CLng(h(2))
        End If
        If CLng(h(0)) > 23 Or CLng(h(1)) > 59 Or sec > 59 Then Exit Function
        data = data + TimeSerial(CLng(h(0)), CLng(h(1)), sec)
    End If
    DataDinValoare = data
End Function

Private Function CifreData(ByVal s As String, ByVal maxim As Long) As Boolean
    CifreData = Len(s) > 0 And Len(s) <= maxim And Not (s Like "*[!0-9]*")
End Function

' Mesaj pentru comanda PT salvata cu Approval Framework: Notification (needs unblock, fara facturare).
' v3.77: cu clientul (Sold-to), ca sa stii la ce tichet ceri aprobarea si pentru ce comanda.
Public Function MesajDoarComandaUnblock(ByVal nrComanda As String, ByVal tichet As String, _
                                        Optional ByVal client As String = "") As String
    Dim cmd As String, cine As String, cl As String

    nrComanda = Trim$(nrComanda)
    tichet = Trim$(tichet)
    cl = Trim$(client)                          ' parametrul optional nu se modifica (LibreOffice se opreste)
    cmd = IIf(Len(nrComanda) > 0, "comanda " & nrComanda, "comanda (numarul il vezi in SAP)")
    cine = IIf(Len(cl) > 0, "Clientul " & cl & " necesita aprobare", "Comanda necesita aprobare")
    If Len(tichet) > 0 Then
        MesajDoarComandaUnblock = cine & ": tichetul " & tichet & " -> " & cmd & _
                                  " (needs unblock - Approval Framework). Nefacturat; tichetul ramane deschis: " & _
                                  "cere aprobarea in tichet."
    Else
        MesajDoarComandaUnblock = cine & ": " & cmd & " (needs unblock - Approval Framework). Nefacturat."
    End If
End Function

' v4.09: comanda blocata de Approval Framework (VF01 nu a facturat) si ce s-a intamplat cu tichetul: tichetOk = tichetul
' e pe Awaiting Info (Mark as Awaiting Info), cu Sales Order Numbers si comentariul; altfel detaliu spune ce lipseste.
Public Function MesajComandaBlocata(ByVal nrComanda As String, ByVal tichet As String, ByVal client As String, _
                                    ByVal tichetOk As Boolean, ByVal detaliu As String) As String
    Dim nr As String, t As String, cl As String, det As String, s As String

    nr = Trim$(nrComanda)
    t = Trim$(tichet)
    cl = Trim$(client)
    det = Trim$(detaliu)
    s = IIf(Len(cl) > 0, "Clientul " & cl & " necesita aprobare", "Comanda necesita aprobare") & ": " & _
        IIf(Len(t) > 0, "tichetul " & t & " -> ", "") & _
        IIf(Len(nr) > 0, "comanda " & nr, "comanda (numarul il vezi in SAP)") & _
        " (blocata - Approval Framework). Nefacturat"
    If Len(t) = 0 Then
        s = s & "."
    ElseIf tichetOk Then
        s = s & "; tichetul e pe Awaiting Info, cu Sales Order Numbers si comentariul pentru deblocare."
    Else
        s = s & "; tichetul NU e pe Awaiting Info" & IIf(Len(det) > 0, " (" & det & ")", "") & _
            ": fa-o de mana (Sales Order Numbers, comentariul, Mark as Awaiting Info)."
    End If
    MesajComandaBlocata = s
End Function

' v3.77: un rand din raportul final pentru o comanda care necesita aprobare: "AFC... -> comanda N (client C)".
Public Function LinieAprobare(ByVal tichet As String, ByVal nrComanda As String, ByVal client As String) As String
    Dim s As String

    tichet = Trim$(tichet)
    nrComanda = Trim$(nrComanda)
    client = Trim$(client)
    s = IIf(Len(tichet) > 0, tichet, "(fara tichet)") & " -> comanda " & IIf(Len(nrComanda) > 0, nrComanda, "(vezi in SAP)")
    If Len(client) > 0 Then s = s & " (client " & client & ")"
    LinieAprobare = s
End Function

' v3.77: tichetul altei rulari care are deja comanda nrComanda in Rezultate ("" = niciunul). Dupa Approval Framework,
' /nVA03 arata ultima comanda salvata: daca e a altui tichet, comanda acestui tichet nu s-a salvat.
Public Function TichetCuComanda(ByRef v As Variant, ByVal nrComanda As String, ByVal tichetCurent As String) As String
    TichetCuComanda = TichetCuDocument(v, "COMANDA", nrComanda, tichetCurent)
End Function

' v3.79: tichetul altei rulari care are deja documentul (tip = COMANDA sau FACTURA, numarul nr) in Rezultate ("" = niciunul).
' Dupa o salvare nereusita, SAP propune in VF02 / FB03 (sau exporta in V.21) numarul documentului de dinainte, adica al
' tichetului anterior: un numar care e deja al altui tichet nu e documentul acestui tichet. Randurile fara tichet nu conteaza.
Public Function TichetCuDocument(ByRef v As Variant, ByVal tip As String, ByVal nr As String, ByVal tichetCurent As String) As String
    Dim r As Long
    Dim tichet As String, tipCautat As String, numar As String

    numar = Trim$(nr)
    tipCautat = UCase$(Trim$(tip))
    If Len(numar) = 0 Or Len(tipCautat) = 0 Or Not IsArray(v) Then Exit Function
    If UBound(v, 2) < C_TICHET Then Exit Function
    For r = UBound(v, 1) To LBound(v, 1) Step -1
        If UCase$(Trim$(CStr(v(r, C_TIP)))) = tipCautat And Trim$(CStr(v(r, C_NUMAR))) = numar Then
            tichet = Trim$(CStr(v(r, C_TICHET)))
            If Len(tichet) > 0 And tichet <> FARA_TICHET And StrComp(tichet, Trim$(tichetCurent), vbTextCompare) <> 0 Then
                TichetCuDocument = tichet
                Exit Function
            End If
        End If
    Next r
End Function

' v3.79: oprirea cand documentul citit din SAP e al altui tichet (C1 din auditul v3.78).
Public Function MesajDocumentAltTichet(ByVal tip As String, ByVal nr As String, ByVal altTichet As String, _
                                       ByVal tichet As String) As String
    Dim ce As String

    ce = IIf(UCase$(Trim$(tip)) = "COMANDA", "comanda", "factura")
    MesajDocumentAltTichet = UCase$(Trim$(tip)) & " citita din SAP (" & Trim$(nr) & ") e deja in Rezultate la tichetul " & _
        Trim$(altTichet) & ": SAP a aratat numarul altui document, deci " & ce & " tichetului " & Trim$(tichet) & _
        " probabil NU s-a creat. Nu inchid tichetul. Verifica in SAP ce s-a salvat inainte de orice reluare."
End Function

' v3.77: randul OPRIT din Rezultate: tot ce trebuie ca sa vezi unde s-a oprit tichetul si ce s-a creat deja.
' create = ";COMANDA;FACTURA;" (pasii care creeaza documente au rulat); comenzi / facturi = numerele citite (vbCrLf).
Public Function RezumatOprire(ByVal pas As String, ByVal motiv As String, ByVal stareTichet As String, _
                              ByVal comenzi As String, ByVal facturi As String, ByVal create As String, _
                              ByVal client As String) As String
    Dim s As String, cr As String

    motiv = Trim$(Replace(Replace(Replace(motiv, vbCrLf, " "), vbCr, " "), vbLf, " "))
    If Len(motiv) > 300 Then motiv = Left$(motiv, 297) & "..."
    cr = Trim$(Replace(create, ";", " "))
    cr = Replace(cr, " ", ", ")
    s = Trim$(pas) & ": " & motiv
    s = s & " | stare tichet: " & IIf(Len(Trim$(stareTichet)) > 0, Trim$(stareTichet), "-")
    s = s & " | documente create: " & IIf(Len(cr) > 0, cr, "niciunul")
    s = s & " | comenzi: " & ListaScurta(comenzi)
    s = s & " | facturi: " & ListaScurta(facturi)
    If Len(Trim$(client)) > 0 Then s = s & " | client: " & Trim$(client)
    RezumatOprire = s
End Function

Private Function ListaScurta(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, vbCrLf, ", "), vbLf, ", "))
    If Len(s) = 0 Then s = "-"
    ListaScurta = s
End Function

' v3.77: textul raportului de la sfarsitul listei de tichete, cu tichetele care cer aprobare separat.
' probleme / aprobari: cate un rand pe tichet ("  - ..."), unite cu vbCrLf. v3.78: randurile cu MARCAJ_APROBARE_SN
' (aprobarea ServiceNow, tichetul nu a intrat in SAP) au partea lor, separat de comenzile care cer aprobare in SAP.
Public Function TextRaportLista(ByVal total As Long, ByVal reusite As Long, ByVal cuProbleme As Long, _
                                ByVal probleme As String, ByVal aprobari As String) As String
    Dim s As String, sap As String, sn As String
    Dim nSap As Long, nSn As Long

    ImparteAprobari aprobari, sap, nSap, sn, nSn
    s = "Procesare lista tichete terminata (" & total & " tichete):" & vbCrLf & _
        "  - Rezolvate: " & reusite & vbCrLf & _
        "  - Cu probleme: " & cuProbleme
    If nSap > 0 Then s = s & vbCrLf & "  - Necesita aprobare (comanda facuta, nefacturata): " & nSap
    If nSn > 0 Then s = s & vbCrLf & "  - Aprobare ServiceNow (nu au intrat in SAP): " & nSn
    If nSap > 0 Then s = s & vbCrLf & vbCrLf & "NECESITA APROBARE - cere aprobarea in tichet (tichet -> comanda):" & vbCrLf & sap
    If nSn > 0 Then s = s & vbCrLf & vbCrLf & "APROBARE SERVICENOW - reia tichetele dupa aprobare:" & vbCrLf & sn
    If Len(probleme) > 0 Then s = s & vbCrLf & vbCrLf & "Tichete cu probleme:" & vbCrLf & probleme
    TextRaportLista = s
End Function

' v3.79 (N7): fereastra Windows (MsgBox) arata cel mult ~1000 de caractere: un raport mai lung se scurteaza pe un rand
' intreg, cu trimitere la fisierul cu tot raportul (cale gol = fara trimitere).
Public Function TextScurtPentruMesaj(ByVal text As String, ByVal cale As String) As String
    Const MAX_MESAJ As Long = 900
    Dim s As String, p As Long

    s = text
    If Len(s) > MAX_MESAJ Then
        s = Left$(s, MAX_MESAJ)
        p = InStrRev(s, vbCrLf)
        If p > MAX_MESAJ \ 2 Then s = Left$(s, p - 1)
        s = s & vbCrLf & "  ... (raportul continua"
        s = s & IIf(Len(cale) > 0, " in fisier)", ")")
    End If
    If Len(cale) > 0 Then s = s & vbCrLf & vbCrLf & "Raportul complet: " & cale & vbCrLf & "(Panou > ... > Raportul ultimei liste)"
    TextScurtPentruMesaj = s
End Function

' v3.78: randul raportului pentru un tichet oprit inainte de SAP de aprobarea ServiceNow.
Public Function LinieAprobareSN(ByVal tichet As String, ByVal text As String) As String
    tichet = Trim$(tichet)
    LinieAprobareSN = IIf(Len(tichet) > 0, tichet, "(fara tichet)") & MARCAJ_APROBARE_SN & Trim$(text)
End Function

' v3.78: mesajul de la sfarsitul unei rulari pe un singur tichet care cere aprobare (in SAP si / sau in ServiceNow).
Public Function TextAprobareSingur(ByVal aprobari As String) As String
    Dim s As String, sap As String, sn As String
    Dim nSap As Long, nSn As Long

    ImparteAprobari aprobari, sap, nSap, sn, nSn
    If nSap > 0 Then
        s = "NECESITA APROBARE - comanda e facuta, dar nefacturata. Cere aprobarea in tichet (tichet -> comanda):" & _
            vbCrLf & sap & vbCrLf & vbCrLf & "Detaliile sunt in Log si in Rezultate (DE VERIFICAT)."
    End If
    If nSn > 0 Then
        s = s & IIf(Len(s) > 0, vbCrLf & vbCrLf, "") & "APROBARE SERVICENOW - tichetul nu a intrat in SAP:" & vbCrLf & sn & _
            vbCrLf & vbCrLf & "Detaliile sunt in Log (APROBARE SERVICENOW) si in Rezultate (SARIT)."
    End If
    TextAprobareSingur = s
End Function

' Randurile de aprobare (unite cu vbCrLf) impartite: cele din SAP si cele din ServiceNow (MARCAJ_APROBARE_SN).
Private Sub ImparteAprobari(ByVal aprobari As String, ByRef sap As String, ByRef nSap As Long, ByRef sn As String, ByRef nSn As Long)
    Dim linii() As String
    Dim i As Long

    sap = ""
    sn = ""
    nSap = 0
    nSn = 0
    If Len(aprobari) = 0 Then Exit Sub
    linii = Split(aprobari, vbCrLf)
    For i = LBound(linii) To UBound(linii)
        If Len(Trim$(linii(i))) > 0 Then
            If InStr(linii(i), MARCAJ_APROBARE_SN) > 0 Then
                sn = sn & IIf(nSn > 0, vbCrLf, "") & linii(i)
                nSn = nSn + 1
            Else
                sap = sap & IIf(nSap > 0, vbCrLf, "") & linii(i)
                nSap = nSap + 1
            End If
        End If
    Next i
End Sub
