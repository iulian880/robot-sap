Attribute VB_Name = "EditorPasi"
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
'  EditorPasi - foile de pasi (Pasi_S4, Pasi_PT, ...).
'
'  Fiecare sistem are foaia lui, cu un tabel Excel (capul pe randul 12):
'    Nr | Activ | Bloc | Fereastra | Titlu contine | Actiune | Valoare |
'    Creeaza | Timeout sec | Observatii
'
'  - Nr se renumeroteaza singur.
'  - Activ = NU sare pasul fara sa il stergi.
'  - Bloc grupeaza pasii (Incarcare fisier, Creare comenzi, ...);
'    din Panou poti sari un bloc intreg.
'
'  Aici sunt si butoanele din capul foii (pas nou, pauza, muta,
'  sterge, renumeroteaza, valideaza) si validarea folosita la pornire.
' =====================================================================

Public Const RAND_CAP_PASI As Long = 12

Public Const P_NR As Long = 1
Public Const P_ACTIV As Long = 2
Public Const P_BLOC As Long = 3
Public Const P_FER As Long = 4
Public Const P_TITLU As Long = 5
Public Const P_ACT As Long = 6
Public Const P_VAL As Long = 7
Public Const P_CREEAZA As Long = 8
Public Const P_TIMEOUT As Long = 9
Public Const P_OBS As Long = 10
Public Const NR_COL_PASI As Long = 10
' Starea rularii pe foaia pasilor (v3.37, StareRulareInceput / StareRularePas)
Public Const RULARE_IN_LUCRU As String = "IN LUCRU"
Public Const RULARE_OK As String = "OK"
Public Const RULARE_SARIT As String = "SARIT"
Public Const RULARE_OPRIT As String = "OPRIT"
Public Const RULARE_STOP_TEST As String = "STOP TEST"
Private Const ANTET_RULARE As String = "Rulare"

Public Const ACTIUNI As String = "TASTE,TEXT,ASTEAPTA,ASTEAPTA_SCHIMBARE,ASTEAPTA_LISTA,TASTE_PANA_LA,TASTE_DACA_APARE,CITESTE,ASTEAPTA_FISIER,DACA,PAUZA,CLIPBOARD,EXPORT,TICHET_DESCHIDE,TICHET_INCHIDE,CREDIT_LIMIT,FACTURA_MAIL,BINDER_FINAL,FORMULAR_URMATOR,CONFIRMA_COMANDA,VERIFICA"

Private Const LATIME_BUTON As Single = 112

' =====================================================================
'  Citire si validare (folosite si de Flux la pornire)
' =====================================================================
Public Function TabelPasi(ByVal ws As Worksheet) As ListObject
    If ws.ListObjects.Count = 0 Then
        Err.Raise ERR_CONFIG, "EditorPasi", "Foaia " & ws.Name & " nu are tabelul de pasi. " & _
                  "Apasa ""Pregateste foile"" in Panou."
    End If
    Set TabelPasi = ws.ListObjects(1)
End Function

' Tot tabelul intr-un tablou (randuri x 10 coloane), dintr-o singura citire.
' =====================================================================
'  Starea rularii pe foaia pasilor (v3.37): coloana de dupa tabel ("Rulare")
'  primeste IN LUCRU / OK / SARIT / OPRIT / STOP TEST, iar regulile de mai jos
'  (prioritate maxima, peste culorile actiunilor) coloreaza tot randul.
'  Se goleste la pornirea fiecarei rulari; pasul OPRIT ramane rosu pana atunci.
'  Erorile de aici nu opresc niciodata robotul.
' =====================================================================

Public Sub StareRulareInceput(ByVal ws As Worksheet)
    Dim lo As ListObject
    Dim col As Long, r1 As Long, n As Long, i As Long
    Dim litera As String, f As String
    Dim zona As Range

    On Error Resume Next
    Set lo = TabelPasi(ws)
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    col = lo.Range.Column + NR_COL_PASI
    r1 = lo.DataBodyRange.Row
    n = lo.DataBodyRange.Rows.Count
    ws.Range(ws.Cells(r1, col), ws.Cells(r1 + n + 200, col)).ClearContents
    With ws.Cells(lo.HeaderRowRange.Row, col)
        .Value = ANTET_RULARE
        .Font.Bold = True
        .Font.Color = Tema.CUL_SLATE
        .HorizontalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(r1, col), ws.Cells(r1 + n - 1, col)).HorizontalAlignment = xlCenter

    ' regulile vechi ale starii (formula pe coloana ei) se refac pe tabelul de acum
    litera = Split(ws.Cells(1, col).Address(True, False), "$")(0)
    For i = ws.Cells.FormatConditions.Count To 1 Step -1
        f = ""
        f = ws.Cells.FormatConditions(i).Formula1
        If InStr(1, f, "$" & litera, vbTextCompare) > 0 Then ws.Cells.FormatConditions(i).Delete
    Next i
    Set zona = ws.Range(ws.Cells(r1, lo.Range.Column), ws.Cells(r1 + n - 1, col))
    RegulaStare zona, litera, r1, RULARE_STOP_TEST, Tema.CUL_FUNDAL_ALBASTRU, Tema.CUL_ALBASTRU_TEXT, True
    RegulaStare zona, litera, r1, RULARE_SARIT, Tema.CUL_FUNDAL_GRI, Tema.CUL_SLATE, False
    RegulaStare zona, litera, r1, RULARE_OK, Tema.CUL_FUNDAL_VERDE, Tema.CUL_VERDE_TEXT, False
    RegulaStare zona, litera, r1, RULARE_IN_LUCRU, Tema.CUL_FUNDAL_AMBRA, Tema.CUL_AMBRA_TEXT, True
    RegulaStare zona, litera, r1, RULARE_OPRIT, Tema.CUL_ROSU, Tema.CUL_ALB, True
End Sub

Private Sub RegulaStare(ByVal zona As Range, ByVal litera As String, ByVal r1 As Long, ByVal stare As String, _
                        ByVal fundal As Long, ByVal culText As Long, ByVal gros As Boolean)
    Dim fc As Object

    Set fc = Tema.RegulaCF(zona, "=$" & litera & r1 & "=""" & stare & """", fundal, culText, gros, False, True)
    If Not fc Is Nothing Then fc.SetFirstPriority
End Sub

' Starea pasului de pe randul r al tabelului (acelasi r ca in CitestePasi).
Public Sub StareRularePas(ByVal ws As Worksheet, ByVal r As Long, ByVal stare As String)
    Dim lo As ListObject

    On Error Resume Next
    If ws Is Nothing Or r < 1 Then Exit Sub
    Set lo = TabelPasi(ws)
    If lo Is Nothing Then Exit Sub
    ws.Cells(lo.DataBodyRange.Row + r - 1, lo.Range.Column + NR_COL_PASI).Value = stare
End Sub

' Numarul pasului marcat OPRIT in coloana Rulare (ramas de la o oprire, salvat cu fisierul); 0 daca nu e niciunul.
Public Function PasOprit(ByVal ws As Worksheet) As Long
    Dim lo As ListObject
    Dim v As Variant
    Dim r As Long

    On Error GoTo Gata
    If ws Is Nothing Then Exit Function
    Set lo = TabelPasi(ws)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.DataBodyRange.Resize(, NR_COL_PASI + 1).Value
    For r = 1 To UBound(v, 1)
        If CStr(v(r, NR_COL_PASI + 1)) = RULARE_OPRIT Then
            PasOprit = CLng(Val(CStr(v(r, P_NR))))
            Exit Function
        End If
    Next r
Gata:
End Function

Public Function CitestePasi(ByVal ws As Worksheet) As Variant
    Dim lo As ListObject

    Set lo = TabelPasi(ws)
    If lo.DataBodyRange Is Nothing Then
        Err.Raise ERR_CONFIG, "EditorPasi", "Foaia " & ws.Name & " nu are niciun pas."
    End If
    CitestePasi = lo.DataBodyRange.Resize(, NR_COL_PASI).Value
End Function

' "Invata diferenta": pasii noi (tablou n x NR_COL_PASI) intra inaintea pasului cu
' Nr = nrPas; toti pasii se renumeroteaza 1, 2, 3... Daca pasul nrPas nu mai exista,
' pasii noi intra la sfarsit. Pasii de acum raman.
Public Sub InsereazaPasi(ByVal profil As String, ByVal nrPas As Long, ByRef noi As Variant)
    Dim ws As Worksheet
    Dim v As Variant
    Dim rez() As Variant
    Dim n As Long, nNoi As Long, i As Long, k As Long, c As Long, unde As Long

    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Err.Raise ERR_CONFIG, "EditorPasi", "Lipseste foaia " & Setari.NumeFoaiePasi(profil) & "."
    v = CitestePasi(ws)
    n = UBound(v, 1)
    nNoi = UBound(noi, 1)
    unde = n + 1
    For i = 1 To n
        If IsNumeric(v(i, P_NR)) And Len(Trim$(CStr(v(i, P_NR)))) > 0 Then
            If CLng(v(i, P_NR)) = nrPas Then
                unde = i
                Exit For
            End If
        End If
    Next i
    ReDim rez(1 To n + nNoi, 1 To NR_COL_PASI)
    For i = 1 To unde - 1
        k = k + 1
        For c = 1 To NR_COL_PASI
            rez(k, c) = v(i, c)
        Next c
    Next i
    For i = 1 To nNoi
        k = k + 1
        For c = 1 To NR_COL_PASI
            rez(k, c) = noi(i, c)
        Next c
    Next i
    For i = unde To n
        k = k + 1
        For c = 1 To NR_COL_PASI
            rez(k, c) = v(i, c)
        Next c
    Next i
    For k = 1 To n + nNoi
        rez(k, P_NR) = k
    Next k
    Importa.ScriePasi profil, rez
End Sub

Public Function PrimulRand(ByVal ws As Worksheet) As Long
    PrimulRand = TabelPasi(ws).HeaderRowRange.Row + 1
End Function

Public Function EsteActiv(ByRef v As Variant, ByVal r As Long) As Boolean
    EsteActiv = (UCase$(Trim$(CStr(v(r, P_ACTIV)))) <> "NU")
End Function

' Toate problemele pasilor activi, cate una pe linie. "" = totul e in regula.
' "gresite" primeste indicii (in v) ai randurilor cu probleme.
Public Function ProblemePasi(ByRef v As Variant, ByVal primulRand As Long, ByVal gresite As Collection) As String
    Dim r As Long, nActive As Long
    Dim fer As String, act As String, valoare As String, creeaza As String, activ As String
    Dim parti() As String
    Dim unde As String, rez As String, problema As String

    For r = 1 To UBound(v, 1)
        If Len(Trim$(CStr(v(r, P_NR)))) > 0 Or Len(Trim$(CStr(v(r, P_ACT)))) > 0 Then
            unde = "Pas " & Trim$(CStr(v(r, P_NR))) & " (randul " & (primulRand + r - 1) & "): "
            activ = UCase$(Trim$(CStr(v(r, P_ACTIV))))
            fer = UCase$(Trim$(CStr(v(r, P_FER))))
            act = UCase$(Trim$(CStr(v(r, P_ACT))))
            valoare = Trim$(CStr(v(r, P_VAL)))
            creeaza = UCase$(Trim$(CStr(v(r, P_CREEAZA))))
            problema = ""

            If activ <> "" And activ <> "DA" And activ <> "NU" Then
                problema = "Activ trebuie sa fie DA sau NU."
            ElseIf activ <> "NU" Then
                nActive = nActive + 1
                problema = ProblemaPas(v, r, fer, act, valoare, creeaza)
            End If

            If Len(problema) > 0 Then
                rez = rez & unde & problema & vbCrLf
                gresite.Add r
            End If
        End If
    Next r

    If nActive = 0 And Len(rez) = 0 Then rez = "Niciun pas activ (toti au Activ = NU)." & vbCrLf
    ProblemePasi = rez
End Function

Private Function ProblemaPas(ByRef v As Variant, ByVal r As Long, ByVal fer As String, ByVal act As String, _
                             ByVal valoare As String, ByVal creeaza As String) As String
    Dim parti() As String
    Dim t As String

    If fer <> "SAP" And fer <> "POPUP" And fer <> "WEB" And fer <> "-" Then
        ProblemaPas = "Fereastra trebuie sa fie SAP, POPUP, WEB sau -"
        Exit Function
    End If
    If creeaza <> "" And creeaza <> "COMANDA" And creeaza <> "FACTURA" Then
        ProblemaPas = "Creeaza trebuie sa fie gol, COMANDA sau FACTURA."
        Exit Function
    End If
    t = Trim$(CStr(v(r, P_TIMEOUT)))
    If Len(t) > 0 Then
        If Not IsNumeric(t) Then
            ProblemaPas = "Timeout sec trebuie sa fie un numar (sau gol)."
            Exit Function
        End If
    End If

    Select Case act
        Case "TASTE_PANA_LA"
            parti = Split(valoare, "|")
            If fer = "-" Then
                ProblemaPas = "TASTE_PANA_LA are nevoie de Fereastra SAP, POPUP sau WEB."
            ElseIf Len(Trim$(CStr(v(r, P_TITLU)))) = 0 Then
                ProblemaPas = "TASTE_PANA_LA: Titlu contine = titlul la care trebuie sa ajunga (de ex. SAP Easy Access)."
            ElseIf Len(valoare) = 0 Or UBound(parti) > 1 Then
                ProblemaPas = "TASTE_PANA_LA: Valoare = taste|maxim apasari (de ex. F3|4)."
            ElseIf UBound(parti) = 1 Then
                If Not IsNumeric(Trim$(parti(1))) Then
                    ProblemaPas = "TASTE_PANA_LA: dupa | vine numarul maxim de apasari (1-10)."
                ElseIf Val(parti(1)) < 1 Or Val(parti(1)) > 10 Then
                    ProblemaPas = "TASTE_PANA_LA: dupa | vine numarul maxim de apasari (1-10)."
                End If
            End If
        Case "TASTE", "TEXT", "ASTEAPTA", "ASTEAPTA_SCHIMBARE", "TASTE_DACA_APARE", "CITESTE"
            If fer = "-" Then
                ProblemaPas = act & " are nevoie de Fereastra SAP, POPUP sau WEB."
            ElseIf Len(Trim$(CStr(v(r, P_TITLU)))) = 0 Then
                ProblemaPas = "lipseste Titlu contine (titlul ferestrei asteptate)."
            ElseIf act = "ASTEAPTA_SCHIMBARE" Then
                If Not ValoareAsteptareValida(valoare, fer) Then
                    ProblemaPas = "ASTEAPTA_SCHIMBARE: liniste|rezerva (ms), sau la SAP liniste|0|titlu popup; " & _
                                  "la SAP si liniste|rezerva|MIN:<pixeli>[|FARA_SCB:<bloc>] (v4.12)."
                End If
            ElseIf act = "CITESTE" Then
                If UCase$(valoare) <> "FACTURA" And UCase$(valoare) <> "COMANDA" And UCase$(valoare) <> "TICHET" Then
                    ProblemaPas = "CITESTE: Valoare = FACTURA sau COMANDA (numarul propus de SAP in camp) sau TICHET (numarul tichetului din titlul paginii)."
                End If
            ElseIf act <> "ASTEAPTA" And act <> "TASTE_DACA_APARE" And Len(valoare) = 0 Then
                ProblemaPas = "Valoare este goala."
            End If
        Case "VERIFICA"
            ProblemaPas = ProblemaVerifica(v, r, fer, valoare)
        Case "CONFIRMA_COMANDA"
            If fer <> "SAP" Or Len(Trim$(CStr(v(r, P_TITLU)))) = 0 Then
                ProblemaPas = "CONFIRMA_COMANDA: Fereastra SAP si titlul care confirma salvarea comenzii."
            End If
        Case "ASTEAPTA_FISIER"
            If fer <> "-" Then ProblemaPas = "ASTEAPTA_FISIER se pune cu Fereastra - (asteapta fisierul descarcat in Downloads, nu o fereastra)."
        Case "TICHET_DESCHIDE"
            If fer <> "-" Then ProblemaPas = "TICHET_DESCHIDE se pune cu Fereastra - (lucreaza prin Edge-ul robotului si API-ul ServiceNow)."
        Case "CREDIT_LIMIT"
            If fer <> "-" Then
                ProblemaPas = "CREDIT_LIMIT se pune cu Fereastra - (verifica singur ecranul SAP din fata)."
            ElseIf Len(Trim$(valoare)) = 0 Then
                ProblemaPas = "CREDIT_LIMIT: Valoare = titlul ecranului care ramane la credit limit (de ex. Add Customer Item)."
            End If
        Case "FACTURA_MAIL", "BINDER_FINAL"
            If fer <> "-" Then
                ProblemaPas = act & " se pune cu Fereastra - (lucreaza cu Outlook, Excel si Python, nu cu o fereastra SAP)."
            ElseIf act = "FACTURA_MAIL" And InStr(valoare, "{FACTURI}") = 0 And InStr(valoare, "{FACTURA}") = 0 Then
                ProblemaPas = "FACTURA_MAIL: Valoare = {FACTURA} (ultima factura citita cu CITESTE FACTURA) sau {FACTURI}."
            ElseIf act = "BINDER_FINAL" And InStr(valoare, "{FACTURI}") = 0 Then
                ProblemaPas = act & ": Valoare = {FACTURI} (numarul documentului citit cu CITESTE FACTURA)."
            End If
        Case "FORMULAR_URMATOR"
            If fer <> "-" Then ProblemaPas = "FORMULAR_URMATOR se pune cu Fereastra - (incarca formularul urmator al tichetului, nu asteapta o fereastra)."
        Case "TICHET_INCHIDE"
            If fer <> "-" Then
                ProblemaPas = "TICHET_INCHIDE se pune cu Fereastra - (lucreaza prin Edge-ul robotului si API-ul ServiceNow)."
            ElseIf InStr(valoare, "{FACTURI}") = 0 Then
                ProblemaPas = "TICHET_INCHIDE: Valoare = {FACTURI} (facturile citite in rulare, cu care se inchide tichetul)."
            End If
        Case "ASTEAPTA_LISTA"
            If fer <> "-" Then
                ProblemaPas = "ASTEAPTA_LISTA se pune cu Fereastra - (asteapta lista de istoric a SAP de sub campul scris la pasul de dinainte)."
            ElseIf Len(valoare) > 0 And Not IsNumeric(valoare) Then
                ProblemaPas = "ASTEAPTA_LISTA: Valoare = cat o astept cel mult, in milisecunde (de ex. 1500), sau gol."
            End If
        Case "DACA"
            If fer <> "-" Then
                ProblemaPas = "DACA se pune cu Fereastra - (e o conditie, nu asteapta nicio fereastra)."
            ElseIf InStr(valoare, "{") = 0 Then
                ProblemaPas = "DACA: Valoare = o valoare din formular, de ex. {F:LZB-Kennzeichen (1)|PRIMUL}. Goala in formular = se sar pasii urmatori din acelasi bloc."
            ElseIf Len(Trim$(CStr(v(r, P_BLOC)))) = 0 Then
                ProblemaPas = "DACA are nevoie de Bloc: pasii urmatori din acelasi bloc ruleaza doar daca valoarea e completata."
            End If
        Case "CLIPBOARD"
            If Len(valoare) = 0 Then ProblemaPas = "Valoare este goala."
        Case "PAUZA"
            If Not IsNumeric(valoare) Or Len(valoare) = 0 Then ProblemaPas = "PAUZA are nevoie de milisecunde in Valoare (ex. 1000 = o secunda)."
        Case "EXPORT"
            parti = Split(valoare, ";")
            If UBound(parti) <> 2 And UBound(parti) <> 3 Then
                ProblemaPas = "EXPORT are forma nume;coloana (litera sau numele din capul de tabel);COMENZI sau FACTURI" & _
                              " (la COMENZI, optional ;coloana clientului, de ex. ;Customer)"
            ElseIf UBound(parti) = 3 And UCase$(Trim$(parti(2))) <> "COMENZI" Then
                ProblemaPas = "a patra parte din EXPORT (coloana clientului) merge doar la COMENZI."
            ElseIf UCase$(Trim$(parti(2))) <> "COMENZI" And UCase$(Trim$(parti(2))) <> "FACTURI" Then
                ProblemaPas = "ultima parte din EXPORT trebuie sa fie COMENZI sau FACTURI."
            ElseIf Len(Trim$(parti(1))) = 0 Then
                ProblemaPas = "a doua parte din EXPORT e coloana: litera (ex. B) sau numele din capul de tabel (ex. SD Doc.)."
            End If
        Case ""
            ProblemaPas = "lipseste Actiune."
        Case Else
            ProblemaPas = "Actiune necunoscuta: '" & act & "'. Variante: " & ACTIUNI
    End Select
End Function

' VERIFICA (v3.98): Fereastra SAP / POPUP cu titlu, Valoare = textul asteptat in camp, optional |RELUARE:<bloc>.
Private Function ProblemaVerifica(ByRef v As Variant, ByVal r As Long, ByVal fer As String, ByVal valoare As String) As String
    Dim asteptat As String, bloc As String

    If fer <> "SAP" And fer <> "POPUP" Then
        ProblemaVerifica = "VERIFICA are nevoie de Fereastra SAP sau POPUP (citeste campul in care e cursorul)."
    ElseIf Len(Trim$(CStr(v(r, P_TITLU)))) = 0 Then
        ProblemaVerifica = "lipseste Titlu contine (titlul ferestrei asteptate)."
    ElseIf Not RitmLogica.DesparteVerifica(valoare, asteptat, bloc) Then
        ProblemaVerifica = "VERIFICA: Valoare = textul asteptat in camp (de ex. {F:Customer Number}), optional " & _
                           "|RELUARE:<bloc> (de ex. {F:Customer Number}|RELUARE:F-22)."
    ElseIf Len(bloc) > 0 Then
        ProblemaVerifica = ProblemaReluare(v, r, bloc)
    End If
End Function

' VERIFICA cu |RELUARE:<bloc>: blocul e la sau inaintea pasului, iar pasii lui de pana aici doar navigheaza in
' SAP (fara Creeaza, fara browser, fara tichet sau fisiere), deci se pot relua dupa /n. "" = bine.
Public Function ProblemaReluare(ByRef v As Variant, ByVal r As Long, ByVal bloc As String) As String
    Dim prim As Long, i As Long

    prim = PrimulRandBloc(v, r, bloc)
    If prim = 0 Then
        ProblemaReluare = "VERIFICA: blocul '" & bloc & "' de dupa RELUARE: nu e la sau inaintea acestui pas."
        Exit Function
    End If
    For i = prim To r
        If Len(Trim$(CStr(v(i, P_NR)))) > 0 And EsteActiv(v, i) Then
            If Not RitmLogica.PasReluabil(CStr(v(i, P_ACT)), CStr(v(i, P_FER)), CStr(v(i, P_CREEAZA))) Then
                ProblemaReluare = "VERIFICA: blocul '" & bloc & "' nu se poate relua de la inceput: pasul " & _
                                  Trim$(CStr(v(i, P_NR))) & " (" & UCase$(Trim$(CStr(v(i, P_ACT)))) & _
                                  ") face mai mult decat taste in SAP. Scoate |RELUARE:."
                Exit Function
            End If
        End If
    Next i
End Function

' Primul rand al blocului (sirul de randuri cu acel Bloc) care contine randul r sau e cel mai apropiat
' inaintea lui; 0 = nu e.
Public Function PrimulRandBloc(ByRef v As Variant, ByVal r As Long, ByVal bloc As String) As Long
    Dim i As Long

    bloc = Trim$(bloc)
    If Len(bloc) = 0 Then Exit Function
    i = r
    Do While i >= LBound(v, 1)
        If StrComp(Trim$(CStr(v(i, P_BLOC))), bloc, vbTextCompare) = 0 Then Exit Do
        i = i - 1
    Loop
    If i < LBound(v, 1) Then Exit Function
    Do While i > LBound(v, 1)
        If StrComp(Trim$(CStr(v(i - 1, P_BLOC))), bloc, vbTextCompare) <> 0 Then Exit Do
        i = i - 1
    Loop
    PrimulRandBloc = i
End Function

' ASTEAPTA_SCHIMBARE: liniste[|rezerva] (ms), sau liniste|0|titlu popup; v4.12: si |MIN:<px>[|FARA_SCB:<bloc>]
' (RitmLogica.OptiuniAsteptare).
Private Function ValoareAsteptareValida(ByVal valoare As String, ByVal fer As String) As Boolean
    Dim liniste As Long, rezerva As Long, minPx As Long
    Dim popup As String, blocFaraScb As String

    If Not RitmLogica.OptiuniAsteptare(valoare, liniste, rezerva, popup, minPx, blocFaraScb) Then Exit Function
    If Len(popup) > 0 And fer <> "SAP" Then Exit Function
    If minPx > 0 And fer <> "SAP" Then Exit Function
    ValoareAsteptareValida = True
End Function

' Blocurile din foaie, in ordinea in care apar.
Public Function Blocuri(ByVal ws As Worksheet) As Collection
    Dim lista As New Collection
    Dim d As Object
    Dim v As Variant
    Dim r As Long
    Dim b As String

    Set Blocuri = lista
    If ws.ListObjects.Count = 0 Then Exit Function
    If ws.ListObjects(1).DataBodyRange Is Nothing Then Exit Function

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    v = ws.ListObjects(1).DataBodyRange.Resize(, NR_COL_PASI).Value
    For r = 1 To UBound(v, 1)
        b = Trim$(CStr(v(r, P_BLOC)))
        If Len(b) > 0 Then
            If Not d.Exists(b) Then
                d.Add b, True
                lista.Add b
            End If
        End If
    Next r
End Function

' Adevarat daca blocul apare in lista (despartita prin ;), fara litere mari/mici.
Public Function InLista(ByVal element As String, ByVal lista As String) As Boolean
    Dim parti() As String
    Dim i As Long

    If Len(Trim$(element)) = 0 Or Len(Trim$(lista)) = 0 Then Exit Function
    parti = Split(lista, ";")
    For i = LBound(parti) To UBound(parti)
        If StrComp(Trim$(parti(i)), Trim$(element), vbTextCompare) = 0 Then
            InLista = True
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------------
'  Modul de procesare (Panou: Process tickets mode / Process files mode)
' ---------------------------------------------------------------------
' Modul tichete: robotul ia formularul din tichet (blocurile de tichete ruleaza).
Public Function ModTichete() As Boolean
    ModTichete = (UCase$(Trim$(Setari.CfgOptional("ModProcesare", "FISIERE"))) = "TICHETE")
End Function

' Blocurile de tichete ale pasilor: cele cu un pas activ WEB, ASTEAPTA_FISIER, TICHET_DESCHIDE,
' TICHET_INCHIDE, FACTURA_MAIL sau BINDER_FINAL (dosarul tichetului, v3.48) (de ex. Tichet). Lista ca BlocuriSarite ("Tichet;Tichet inchidere"); "" = niciunul.
Public Function BlocuriTichet(ByRef v As Variant) As String
    Dim r As Long
    Dim bloc As String, lista As String

    For r = 1 To UBound(v, 1)
        If EsteActiv(v, r) Then
            If UCase$(Trim$(CStr(v(r, P_FER)))) = "WEB" Or InStr(";ASTEAPTA_FISIER;TICHET_DESCHIDE;TICHET_INCHIDE;FACTURA_MAIL;BINDER_FINAL;", _
                                                                ";" & UCase$(Trim$(CStr(v(r, P_ACT)))) & ";") > 0 Then
                bloc = Trim$(CStr(v(r, P_BLOC)))
                If Len(bloc) > 0 And Not InLista(bloc, lista) Then lista = lista & IIf(Len(lista) > 0, ";", "") & bloc
            End If
        End If
    Next r
    BlocuriTichet = lista
End Function

' Blocurile de tichete ale unui sistem ("" daca nu are sau nu are foaie de pasi).
Public Function BlocuriTichetSistem(ByVal profil As String) As String
    Dim ws As Worksheet

    On Error GoTo Gata
    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Exit Function
    BlocuriTichetSistem = BlocuriTichet(CitestePasi(ws))
Gata:
End Function

' Blocurile care nu ruleaza, cu modul de procesare: FISIERE = BlocuriSarite plus blocurile
' de tichete; TICHETE = blocurile de tichete ruleaza (chiar daca sunt in BlocuriSarite).
Public Function BlocuriSariteEfective(ByVal profil As String) As String
    Dim sarite As String, tichet As String
    Dim parti() As String
    Dim i As Long, tichete As Boolean

    sarite = Setari.CfgOptional("BlocuriSarite", "")
    tichet = BlocuriTichetSistem(profil)
    BlocuriSariteEfective = sarite
    If Len(tichet) = 0 Then Exit Function
    tichete = ModTichete()
    parti = Split(tichet, ";")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If tichete And InLista(parti(i), sarite) Then
                sarite = ComutaInLista(parti(i), sarite)          ' tichete: blocul ruleaza
            ElseIf Not tichete And Not InLista(parti(i), sarite) Then
                sarite = ComutaInLista(parti(i), sarite)          ' fisiere: blocul se sare
            End If
        End If
    Next i
    BlocuriSariteEfective = sarite
End Function

' Adauga / scoate un element din lista despartita prin ;
Public Function ComutaInLista(ByVal element As String, ByVal lista As String) As String
    Dim parti() As String
    Dim i As Long
    Dim rez As String, gasit As Boolean

    If Len(Trim$(lista)) > 0 Then
        parti = Split(lista, ";")
        For i = LBound(parti) To UBound(parti)
            If Len(Trim$(parti(i))) > 0 Then
                If StrComp(Trim$(parti(i)), Trim$(element), vbTextCompare) = 0 Then
                    gasit = True
                Else
                    If Len(rez) > 0 Then rez = rez & ";"
                    rez = rez & Trim$(parti(i))
                End If
            End If
        Next i
    End If
    If Not gasit Then
        If Len(rez) > 0 Then rez = rez & ";"
        rez = rez & Trim$(element)
    End If
    ComutaInLista = rez
End Function

' =====================================================================
'  Butoanele din capul foii
' =====================================================================
Public Sub PasNou()
    AdaugaPas False
End Sub

Public Sub PauzaNoua()
    AdaugaPas True
End Sub

Public Sub MutaSus()
    Muta -1
End Sub

Public Sub MutaJos()
    Muta 1
End Sub

Public Sub StergePas()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim idx As Long
    Dim v As Variant

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    Set lo = TabelPasi(ws)
    idx = IndexSelectat(lo)
    If idx = 0 Then
        MsgBox "Selecteaza intai o celula din pasul pe care vrei sa il stergi.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    v = lo.ListRows(idx).Range.Value
    If MsgBox("Sterg pasul " & v(1, P_NR) & "?" & vbCrLf & vbCrLf & _
              v(1, P_ACT) & "  " & v(1, P_VAL) & IIf(Len(CStr(v(1, P_TITLU))) > 0, "   [" & v(1, P_TITLU) & "]", "") & vbCrLf & vbCrLf & _
              "Daca vrei doar sa nu ruleze, pune Activ = NU.", vbYesNo + vbQuestion + vbDefaultButton2, "Robot SAP") <> vbYes Then Exit Sub

    Application.EnableEvents = False
    lo.ListRows(idx).Delete
    Renumeroteaza lo
    Application.EnableEvents = True
End Sub

Public Sub RenumeroteazaActiva()
    Dim ws As Worksheet

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    Application.EnableEvents = False
    Renumeroteaza TabelPasi(ws)
    Application.EnableEvents = True
End Sub

' Verifica foaia si coloreaza cu rosu Nr-ul pasilor cu probleme.
Public Sub ValideazaActiva()
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim v As Variant
    Dim gresite As New Collection
    Dim probleme As String
    Dim i As Variant
    Dim nr As Range
    Dim linii() As String
    Dim n As Long, k As Long, mesaj As String

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    Set lo = TabelPasi(ws)
    If lo.DataBodyRange Is Nothing Then
        MsgBox "Foaia nu are niciun pas.", vbInformation, "Robot SAP"
        Exit Sub
    End If

    v = CitestePasi(ws)
    probleme = ProblemePasi(v, PrimulRand(ws), gresite)

    Set nr = lo.ListColumns(P_NR).DataBodyRange
    nr.Interior.Pattern = xlNone
    nr.Font.Color = CUL_TEXT
    nr.Font.Bold = False
    For Each i In gresite
        nr.Cells(i, 1).Interior.Color = CUL_ROSU
        nr.Cells(i, 1).Font.Color = CUL_ALB
        nr.Cells(i, 1).Font.Bold = True
    Next i

    If Len(probleme) = 0 Then
        For k = 1 To UBound(v, 1)
            If EsteActiv(v, k) Then n = n + 1
        Next k
        MsgBox "Totul este in regula: " & n & " pasi activi din " & UBound(v, 1) & ".", vbInformation, "Robot SAP"
    Else
        linii = Split(probleme, vbCrLf)
        For k = LBound(linii) To UBound(linii)
            If Len(linii(k)) > 0 And k < 15 Then mesaj = mesaj & linii(k) & vbCrLf
        Next k
        If gresite.Count > 15 Then mesaj = mesaj & "... si inca " & (gresite.Count - 15) & vbCrLf
        MsgBox "Am gasit probleme la " & gresite.Count & " pasi (Nr marcat cu rosu):" & vbCrLf & vbCrLf & mesaj, _
               vbExclamation, "Robot SAP"
    End If
End Sub

' "Ruleaza" din foaia de pasi: ruleaza sistemul acestei foi.
Public Sub RuleazaDeAici()
    Dim ws As Worksheet
    Dim profil As String

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    profil = Mid$(ws.Name, Len(Setari.PREFIX_PASI) + 1)
    If StrComp(profil, Setari.ProfilActiv(), vbTextCompare) <> 0 Then
        If MsgBox("Sistemul activ este " & Setari.ProfilActiv() & "." & vbCrLf & _
                  "Trec pe " & profil & " si rulez pasii din aceasta foaie?", vbYesNo + vbQuestion, "Robot SAP") <> vbYes Then Exit Sub
        Setari.CfgSet "SistemActiv", profil
        Interfata.ActualizeazaSigur
    End If
    Interfata.PornesteRobot
End Sub

' =====================================================================
'  Modificari facute de mana in tabel (din ThisWorkbook.SheetChange):
'  completez Activ = DA pe randurile noi si renumerotez.
' =====================================================================
Public Sub LaModificare(ByVal ws As Worksheet, ByVal Target As Range)
    Dim lo As ListObject
    Dim zona As Range, zonaR As Range, c As Range
    Dim activ As Range

    If ws.ListObjects.Count = 0 Then Exit Sub
    Set lo = ws.ListObjects(1)
    If lo.DataBodyRange Is Nothing Then Exit Sub
    Set zona = Intersect(Target, lo.DataBodyRange)
    If zona Is Nothing Then Exit Sub
    If zona.Cells.CountLarge > 5000 Then Exit Sub

    Application.EnableEvents = False
    On Error GoTo Final
    For Each zonaR In zona.Areas
        For Each c In zonaR.Columns(1).Cells
            Set activ = ws.Cells(c.Row, lo.Range.Column + P_ACTIV - 1)
            If Len(Trim$(CStr(activ.Value))) = 0 Then
                If Application.WorksheetFunction.CountA(Intersect(c.EntireRow, lo.DataBodyRange)) > 0 Then activ.Value = "DA"
            End If
        Next c
    Next zonaR
    Renumeroteaza lo
Final:
    Application.EnableEvents = True
End Sub

Public Sub Renumeroteaza(ByVal lo As ListObject)
    Dim n As Long, i As Long
    Dim cur As Variant, v() As Variant
    Dim schimbat As Boolean

    n = lo.ListRows.Count
    If n = 0 Then Exit Sub
    cur = lo.ListColumns(P_NR).DataBodyRange.Value
    ReDim v(1 To n, 1 To 1)
    For i = 1 To n
        v(i, 1) = i
        If n = 1 Then
            If CStr(cur) <> "1" Then schimbat = True
        Else
            If CStr(cur(i, 1)) <> CStr(i) Then schimbat = True
        End If
    Next i
    If schimbat Then lo.ListColumns(P_NR).DataBodyRange.Value = v
End Sub

' =====================================================================
'  Pregatire foi (idempotent). Intoarce True daca a construit ceva.
' =====================================================================
Public Function AsiguraFoaiePasi(ByVal profil As String) As Boolean
    Dim ws As Worksheet, vechi As Worksheet, sursa As Worksheet
    Dim nume As String

    nume = Setari.NumeFoaiePasi(profil)
    Set ws = Foi.FoaieDupaNume(nume)

    If ws Is Nothing Then
        Set vechi = Foi.FoaieDupaNume("Pasi")       ' formatul v2
        Set sursa = PrimaFoaiePasi()
        If Not vechi Is Nothing Then
            MigreazaPasiV2 vechi
            vechi.Name = nume
            Set ws = vechi
        ElseIf Not sursa Is Nothing Then
            Set ws = CopiazaFoaie(sursa, profil)
            MarcheazaDeConfirmat ws, profil
        Else
            Set ws = Foi.FoaieSauNoua(nume)
            ScriePasiImpliciti ws
        End If
        FormateazaPasi ws, profil
        AsiguraFoaiePasi = True
    ElseIf ws.ListObjects.Count = 0 Then
        If CStr(ws.Cells(1, 1).Value) = "Nr" Then MigreazaPasiV2 ws
        FormateazaPasi ws, profil
        AsiguraFoaiePasi = True
    End If

    If ButoanePasi(ws) Then AsiguraFoaiePasi = True
End Function

' Pentru "+ Sistem nou": copiaza foaia sistemului sursa.
Public Sub CopiazaPentruProfil(ByVal sursa As String, ByVal nume As String)
    Dim ws As Worksheet

    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(sursa))
    If ws Is Nothing Then
        AsiguraFoaiePasi nume
    Else
        CopiazaFoaie ws, nume
    End If
End Sub

Public Sub FormateazaPasi(ByVal ws As Worksheet, ByVal profil As String)
    Dim lo As ListObject
    Dim ultim As Long
    Dim zona As Range
    Dim ecran As Boolean, evenimente As Boolean
    Dim r1 As String

    ecran = Application.ScreenUpdating
    evenimente = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 10
        .Font.Color = CUL_TEXT
    End With
    Tema.Banner ws, NR_COL_PASI, "PASI  -  " & profil, _
        "Pasii robotului pentru sistemul " & profil & ". Modifici direct in tabel; butoanele de mai sus adauga, " & _
        "muta si verifica pasii. Sistemul activ se alege din Panou."
    Legenda ws

    ws.Cells(RAND_CAP_PASI, 1).Resize(1, NR_COL_PASI).Value = TitluriPasi()
    If ws.ListObjects.Count = 0 Then
        ultim = ws.Cells(ws.Rows.Count, P_NR).End(xlUp).Row
        If ultim <= RAND_CAP_PASI Then ultim = RAND_CAP_PASI + 1
        Set lo = ws.ListObjects.Add(1, ws.Range(ws.Cells(RAND_CAP_PASI, 1), ws.Cells(ultim, NR_COL_PASI)), , 1)
    Else
        Set lo = ws.ListObjects(1)
    End If
    On Error Resume Next
    lo.Name = NumeTabel(profil)
    On Error GoTo 0
    lo.TableStyle = "TableStyleMedium2"
    lo.ShowTableStyleRowStripes = False
    Tema.CapTabel lo.HeaderRowRange

    ws.Columns(P_NR).ColumnWidth = 5
    ws.Columns(P_ACTIV).ColumnWidth = 7
    ws.Columns(P_BLOC).ColumnWidth = 18
    ws.Columns(P_FER).ColumnWidth = 10
    ws.Columns(P_TITLU).ColumnWidth = 32
    ws.Columns(P_ACT).ColumnWidth = 22
    ws.Columns(P_VAL).ColumnWidth = 44
    ws.Columns(P_CREEAZA).ColumnWidth = 11
    ws.Columns(P_TIMEOUT).ColumnWidth = 12
    ws.Columns(P_OBS).ColumnWidth = 70

    If Not lo.DataBodyRange Is Nothing Then
        lo.ListColumns(P_VAL).DataBodyRange.NumberFormat = "@"
        lo.ListColumns(P_NR).DataBodyRange.NumberFormat = "0"
        lo.ListColumns(P_NR).DataBodyRange.HorizontalAlignment = xlCenter
        lo.ListColumns(P_ACTIV).DataBodyRange.HorizontalAlignment = xlCenter

        Validari lo

        Set zona = lo.DataBodyRange.Offset(0, 1).Resize(, NR_COL_PASI - 1)
        On Error Resume Next
        lo.DataBodyRange.FormatConditions.Delete
        On Error GoTo 0
        r1 = CStr(lo.DataBodyRange.Row)
        Tema.RegulaCF zona, "=$B" & r1 & "=""NU""", CUL_FUNDAL_GRI, CUL_SLATE, False, True, True
        Tema.RegulaCF zona, "=$H" & r1 & "<>""""", CUL_FUNDAL_ROSU, CUL_ROSU_TEXT, True, False, True
        Tema.RegulaCF zona, "=$F" & r1 & "=""EXPORT""", CUL_FUNDAL_VERDE, CUL_VERDE_TEXT, False, False, True
        Tema.RegulaCF zona, "=OR($F" & r1 & "=""TEXT"",$F" & r1 & "=""CLIPBOARD"")", CUL_FUNDAL_ALBASTRU, CUL_ALBASTRU_TEXT, False, False, True
        Tema.RegulaCF zona, "=OR($F" & r1 & "=""PAUZA"",$F" & r1 & "=""ASTEAPTA_SCHIMBARE"")", CUL_FUNDAL_GRI, CUL_SLATE, False, False, True
    End If

    ws.Tab.Color = CUL_ACCENT
    Tema.AspectFereastra ws, RAND_CAP_PASI, 0
    ButoanePasi ws

    Application.EnableEvents = evenimente
    Application.ScreenUpdating = ecran
End Sub

Public Function ButoanePasi(ByVal ws As Worksheet) As Boolean
    Dim b As Boolean

    If Tema.ButonBara(ws, "btnPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 0, LATIME_BUTON, CUL_NAVY, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnPasNou", "+ Pas dupa selectie", "EditorPasi.PasNou", 1, LATIME_BUTON, CUL_ACCENT, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnPauza", "+ Pauza dupa selectie", "EditorPasi.PauzaNoua", 2, LATIME_BUTON, CUL_ACCENT, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnSus", Sym(9650) & "Muta sus", "EditorPasi.MutaSus", 3, LATIME_BUTON, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnJos", Sym(9660) & "Muta jos", "EditorPasi.MutaJos", 4, LATIME_BUTON, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnSterge", Sym(10006) & "Sterge pas", "EditorPasi.StergePas", 5, LATIME_BUTON, CUL_GRI, CUL_ROSU_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnRenumeroteaza", "# Renumeroteaza", "EditorPasi.RenumeroteazaActiva", 6, LATIME_BUTON, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnValideaza", Sym(10004) & "Valideaza pasii", "EditorPasi.ValideazaActiva", 7, LATIME_BUTON, CUL_VERDE, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnRuleaza", Sym(9654) & "Ruleaza acest sistem", "EditorPasi.RuleazaDeAici", 8, LATIME_BUTON + 14, CUL_NAVY, CUL_ALB) Then b = True
    ButoanePasi = b
End Function

Public Function TitluriPasi() As Variant
    TitluriPasi = Array("Nr", "Activ", "Bloc", "Fereastra", "Titlu contine", "Actiune", "Valoare", "Creeaza", "Timeout sec", "Observatii")
End Function

' Textul legendei (randurile 6-10). Acelasi text este in tools/build_v3.py.
Public Function TextLegenda() As Variant
    TextLegenda = Array( _
        "Un rand = un pas. Robotul ruleaza pasii in ordinea Nr, doar cei cu Activ = DA si doar din blocurile bifate in Panou. Nr se renumeroteaza singur.", _
        "Fereastra: SAP = ecranul principal, POPUP = fereastra mica (Save As, Export as), WEB = pagina din browser (de ex. tichetele), - = fara fereastra (PAUZA, CLIPBOARD, EXPORT, ASTEAPTA_FISIER, ASTEAPTA_LISTA, DACA, TICHET_DESCHIDE, TICHET_INCHIDE, CREDIT_LIMIT, FACTURA_MAIL, BINDER_FINAL, FORMULAR_URMATOR).  Titlu contine = un fragment din titlul ferestrei; variante cu |", _
        "Actiune: TASTE | TEXT (tastat; tranzactiile cu Ctrl+V) | ASTEAPTA | ASTEAPTA_SCHIMBARE (cat lucreaza SAP; liniste|rezerva ms) | ASTEAPTA_LISTA (lista de istoric a campului; ms) | TASTE_PANA_LA (ex. F3|4: apasa F3 pana apare Titlu contine) | TASTE_DACA_APARE (doar daca apare fereastra) | CITESTE (FACTURA/COMANDA: numarul propus de SAP; TICHET: din titlul paginii) | ASTEAPTA_FISIER (fisierul descarcat devine fisierul de intrare) | DACA (ex. {F:camp}: gol = se sar pasii urmatori din acelasi bloc) | PAUZA (ms) | CLIPBOARD | EXPORT | TICHET_DESCHIDE (tichetul din Panou + formularul lui) | TICHET_INCHIDE ({FACTURI}: Resolved) | CREDIT_LIMIT (EP1: credit limit -> fara Save, Awaiting Info) | FACTURA_MAIL ({FACTURA}: PDF-ul facturii din Outlook) | BINDER_FINAL ({FACTURI}: binder-ul final) | FORMULAR_URMATOR (EP1 intercompany: alt formular, reia F-22) | VERIFICA (citeste campul: {F:camp}|RELUARE:bloc).  Tasta URMATORUL = campul urmator, dupa o valoare care umple campul", _
        "In Valoare poti folosi: {CALE_FISIER} {NUME_FISIER} {DOSAR_EXPORT} {AZI} {STAMP} {COMENZI} {FACTURI} {FACTURA} {TICHET} {LUNA} {COD_TVA} {TEXT_SPARES} {INTERCOMPANY} {FARA_INTERCOMPANY} {BUSINESS_AREA} {FARA_BUSINESS_AREA} {ITEM2_STANDARD} si {F:camp} (valoare din formular, foaia Sabloane).   Timeout sec gol = TimeoutSec din Config.", _
        "Creeaza = COMANDA / FACTURA marcheaza pasii care salveaza in SAP (in modul Test robotul se opreste inaintea lor).  Culori: gri = asteptari, albastru = TEXT, verde = EXPORT, rosu = creeaza documente, taiat = inactiv.")
End Function

' =====================================================================
'  Interne
' =====================================================================
Private Sub AdaugaPas(ByVal pauza As Boolean)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim idx As Long
    Dim rand As ListRow
    Dim ref As Variant
    Dim fer As String

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    Set lo = TabelPasi(ws)
    idx = IndexSelectat(lo)
    If idx > 0 Then ref = lo.ListRows(idx).Range.Value

    Application.EnableEvents = False
    If idx > 0 And idx < lo.ListRows.Count Then
        Set rand = lo.ListRows.Add(Position:=idx + 1)
    Else
        Set rand = lo.ListRows.Add
    End If

    With rand.Range
        .Cells(1, P_ACTIV).Value = "DA"
        If idx > 0 Then .Cells(1, P_BLOC).Value = ref(1, P_BLOC)
        If pauza Then
            .Cells(1, P_FER).Value = "-"
            .Cells(1, P_ACT).Value = "PAUZA"
            .Cells(1, P_VAL).Value = "1000"
            .Cells(1, P_OBS).Value = "Pauza adaugata manual (milisecunde)"
        Else
            fer = "SAP"
            If idx > 0 Then
                If CStr(ref(1, P_FER)) <> "-" And Len(CStr(ref(1, P_FER))) > 0 Then fer = CStr(ref(1, P_FER))
                If fer <> "-" Then .Cells(1, P_TITLU).Value = ref(1, P_TITLU)
            End If
            .Cells(1, P_FER).Value = fer
            .Cells(1, P_ACT).Value = "TASTE"
            .Cells(1, P_OBS).Value = "Pas nou: completeaza Valoare"
        End If
    End With
    Renumeroteaza lo
    Application.EnableEvents = True
    rand.Range.Cells(1, P_VAL).Select
End Sub

Private Sub Muta(ByVal directie As Long)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim idx As Long, tinta As Long, col As Long
    Dim a As Variant, b As Variant

    If Not FoaiePasiActivaInFereastra(ws) Then Exit Sub
    Set lo = TabelPasi(ws)
    idx = IndexSelectat(lo)
    If idx = 0 Then
        MsgBox "Selecteaza intai o celula din pasul pe care vrei sa il muti.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    tinta = idx + directie
    If tinta < 1 Or tinta > lo.ListRows.Count Then Exit Sub

    col = ActiveCell.Column
    a = lo.ListRows(idx).Range.Value
    b = lo.ListRows(tinta).Range.Value
    Application.EnableEvents = False
    lo.ListRows(idx).Range.Value = b
    lo.ListRows(tinta).Range.Value = a
    Renumeroteaza lo
    Application.EnableEvents = True
    ws.Cells(lo.ListRows(tinta).Range.Row, col).Select
End Sub

Private Function IndexSelectat(ByVal lo As ListObject) As Long
    Dim c As Range

    If lo.DataBodyRange Is Nothing Then Exit Function
    If TypeName(Selection) <> "Range" Then Exit Function
    Set c = ActiveCell
    If c.Worksheet.Name <> lo.Parent.Name Then Exit Function
    If c.Row >= lo.DataBodyRange.Row And c.Row < lo.DataBodyRange.Row + lo.ListRows.Count Then
        IndexSelectat = c.Row - lo.DataBodyRange.Row + 1
    End If
End Function

Private Function FoaiePasiActivaInFereastra(ByRef ws As Worksheet) As Boolean
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    If Not ActiveSheet.Name Like Setari.PREFIX_PASI & "*" Then
        MsgBox "Butonul acesta lucreaza pe o foaie de pasi (Pasi_...).", vbInformation, "Robot SAP"
        Exit Function
    End If
    Set ws = ActiveSheet
    If ws.ListObjects.Count = 0 Then
        MsgBox "Foaia nu are tabelul de pasi. Apasa ""Pregateste foile"" in Panou.", vbExclamation, "Robot SAP"
        Exit Function
    End If
    FoaiePasiActivaInFereastra = True
End Function

Private Sub Validari(ByVal lo As ListObject)
    Tema.ValidareLista lo.ListColumns(P_ACTIV).DataBodyRange, "DA,NU", "DA = ruleaza, NU = sare pasul"
    Tema.ValidareLista lo.ListColumns(P_FER).DataBodyRange, "SAP,POPUP,WEB,-", "SAP = ecran principal, POPUP = fereastra mica, WEB = pagina din browser, - = fara fereastra"
    Tema.ValidareLista lo.ListColumns(P_ACT).DataBodyRange, ACTIUNI, "ASTEAPTA_SCHIMBARE = asteapta cat lucreaza SAP (in loc de PAUZA)"
    Tema.ValidareLista lo.ListColumns(P_CREEAZA).DataBodyRange, "COMANDA,FACTURA", "Gol, sau COMANDA / FACTURA daca pasul salveaza documente in SAP"
    Tema.ValidareNumar lo.ListColumns(P_TIMEOUT).DataBodyRange, "Gol = TimeoutSec din Config"
End Sub

Private Sub Legenda(ByVal ws As Worksheet)
    Dim linii As Variant
    Dim i As Long

    linii = TextLegenda()
    For i = 0 To 4
        With ws.Cells(6 + i, 1)
            .Value = linii(i)
            .Font.Size = 9
            .Font.Color = CUL_SLATE
            .IndentLevel = 1
            .VerticalAlignment = xlCenter
        End With
        ws.Range(ws.Cells(6 + i, 1), ws.Cells(6 + i, NR_COL_PASI)).Interior.Color = CUL_CARD
        ws.Rows(6 + i).RowHeight = 17
    Next i
    ws.Rows(11).RowHeight = 8
End Sub

Private Function PrimaFoaiePasi() As Worksheet
    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like Setari.PREFIX_PASI & "*" And ws.ListObjects.Count > 0 Then
            Set PrimaFoaiePasi = ws
            Exit Function
        End If
    Next ws
End Function

Private Function CopiazaFoaie(ByVal sursa As Worksheet, ByVal profil As String) As Worksheet
    Dim ws As Worksheet

    sursa.Copy After:=sursa
    Set ws = ThisWorkbook.Worksheets(sursa.Index + 1)
    ws.Name = Setari.NumeFoaiePasi(profil)
    On Error Resume Next
    ws.ListObjects(1).Name = NumeTabel(profil)
    On Error GoTo 0
    ws.Cells(1, 1).Value = "PASI  -  " & profil
    ws.Cells(2, 1).Value = "Pasii robotului pentru sistemul " & profil & ". Modifici direct in tabel; butoanele de mai sus adauga, " & _
                           "muta si verifica pasii. Sistemul activ se alege din Panou."
    Set CopiazaFoaie = ws
End Function

Private Function NumeTabel(ByVal profil As String) As String
    Dim i As Long, s As String

    For i = 1 To Len(profil)
        If Mid$(profil, i, 1) Like "[A-Za-z0-9_]" Then s = s & Mid$(profil, i, 1)
    Next i
    NumeTabel = "tblPasi_" & s
End Function

' v2: Nr | Fereastra | Titlu | Actiune | Valoare | Creeaza | Timeout | Obs pe randul 1
Private Sub MigreazaPasiV2(ByVal ws As Worksheet)
    Dim ultim As Long

    Tema.StergeForme ws
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Columns("B:C").Insert
    ws.Range("B1").Value = "Activ"
    ws.Range("C1").Value = "Bloc"
    If ultim >= 2 Then
        ws.Range("B2:B" & ultim).Value = "DA"
        ws.Range("C2:C" & ultim).Value = "Flux"
    End If
    ws.Rows("1:" & (RAND_CAP_PASI - 1)).Insert
End Sub

' Marcheaza in Observatii pasii care probabil difera pe alt sistem.
' Nu schimba nimic altceva: pasii raman identici cu sursa.
Public Sub MarcheazaDeConfirmat(ByVal ws As Worksheet, ByVal profil As String)
    Dim lo As ListObject
    Dim v As Variant
    Dim r As Long
    Dim motiv As String, eticheta As String
    Dim obs() As Variant

    Set lo = TabelPasi(ws)
    If lo.DataBodyRange Is Nothing Then Exit Sub
    v = lo.DataBodyRange.Resize(, NR_COL_PASI).Value
    eticheta = "DE CONFIRMAT pe " & profil & ": "
    For r = 1 To UBound(v, 1)
        motiv = MotivDeConfirmat(CStr(v(r, P_FER)), CStr(v(r, P_TITLU)), CStr(v(r, P_ACT)), CStr(v(r, P_VAL)))
        If Len(motiv) > 0 And InStr(1, CStr(v(r, P_OBS)), eticheta, vbTextCompare) = 0 Then
            v(r, P_OBS) = eticheta & motiv & IIf(Len(CStr(v(r, P_OBS))) > 0, "  |  " & v(r, P_OBS), "")
        End If
    Next r
    ReDim obs(1 To UBound(v, 1), 1 To 1)
    For r = 1 To UBound(v, 1)
        obs(r, 1) = v(r, P_OBS)
    Next r
    Application.EnableEvents = False
    lo.ListColumns(P_OBS).DataBodyRange.Value = obs
    Application.EnableEvents = True
End Sub

Public Function MotivDeConfirmat(ByVal fer As String, ByVal titlu As String, ByVal act As String, ByVal valoare As String) As String
    act = UCase$(Trim$(act))
    fer = UCase$(Trim$(fer))
    valoare = UCase$(valoare)
    If act = "TEXT" And InStr(valoare, "/RB4R/") > 0 Then
        MotivDeConfirmat = "exista tranzactia /RB4R/SD_SO_CR pe acest sistem?"
    ElseIf InStr(1, titlu, "Creation Tool", vbTextCompare) > 0 Then
        MotivDeConfirmat = "titlul ecranului tranzactiei /RB4R/ (vezi Diagnostic ferestre)"
    ElseIf fer = "POPUP" Then
        MotivDeConfirmat = "titlul si ordinea popup-ului"
    ElseIf act = "EXPORT" Then
        MotivDeConfirmat = "coloana cu numerele din export"
    ElseIf act = "TASTE" And (InStr(valoare, "TAB") > 0 Or InStr(valoare, "DOWN") > 0 Or _
                             InStr(valoare, "SHIFT+F10") > 0 Or InStr(valoare, "CTRL+/") > 0) Then
        MotivDeConfirmat = "numarul de taste de navigare depinde de ecran"
    End If
End Function

' Pasii impliciti (blocul Tichet + cei calibrati pe S4), pentru o foaie noua goala.
Private Sub ScriePasiImpliciti(ByVal ws As Worksheet)
    Dim n As Long

    ws.Cells(RAND_CAP_PASI, 1).Resize(1, NR_COL_PASI).Value = TitluriPasi()
    ws.Range(ws.Cells(RAND_CAP_PASI + 1, P_VAL), ws.Cells(RAND_CAP_PASI + 200, P_VAL)).NumberFormat = "@"
    P ws, n, "Tichet", "-", "", "TICHET_DESCHIDE", "", "", "", "Ia tichetul potrivit selectiei din Panou (Primul Open, coada Open sau Ales), il deschide in Edge si descarca formularul din Primary Attachment in Downloads prin API-ul ServiceNow."
    P ws, n, "Tichet", "-", "", "ASTEAPTA_FISIER", "", "", "60", "Asteapta formularul descarcat in Downloads si il ia ca fisier de intrare (reimprospatare): il recunoaste si verifica valorile inainte de SAP. Apoi robotul deschide/aduce SAP (PPT) pentru pasul urmator."
    P ws, n, "Incarcare fisier", "SAP", "SAP Easy Access", "TASTE", "CTRL+/", "", "", "Cursorul ajunge in caseta de comanda"
    P ws, n, "Incarcare fisier", "SAP", "SAP Easy Access", "TEXT", "/n/RB4R/SD_SO_CR", "", "", ""
    P ws, n, "Incarcare fisier", "SAP", "SAP Easy Access", "TASTE", "ENTER", "", "", ""
    P ws, n, "Incarcare fisier", "SAP", "Sales Document Creation Tool", "TEXT", "{CALE_FISIER}", "", "", "Cursorul este deja pe File name"
    P ws, n, "Incarcare fisier", "SAP", "Sales Document Creation Tool", "TASTE", "F8", "", "", "Execute"
    P ws, n, "Creare comenzi", "SAP", "Sales Order Creation Tool", "TASTE", "CTRL+TAB*2 TAB*3 ENTER", "COMANDA", "40", "Butonul Create Sales Order (confirmat)"
    P ws, n, "Creare comenzi", "SAP", "Sales Order Creation Tool", "ASTEAPTA_SCHIMBARE", "3000|10000", "", "300", "Inainte: PAUZA 10000 ms. Asteapta cat lucreaza SAP  |  Timp pentru crearea comenzilor. De calibrat"
    P ws, n, "Export comenzi", "SAP", "Sales Order Creation Tool", "TASTE", "SHIFT+F10", "", "40", "Meniu contextual"
    P ws, n, "Export comenzi", "SAP", "Sales Order Creation Tool", "ASTEAPTA_SCHIMBARE", "250|800", "", "30", "Inainte: PAUZA 800 ms. Asteapta cat lucreaza SAP"
    P ws, n, "Export comenzi", "SAP", "Sales Order Creation Tool", "TASTE", "DOWN*9 ENTER", "", "", "Spreadsheet"
    P ws, n, "Export comenzi", "POPUP", "Export as", "TEXT", "{NUME_FISIER}_ORDERS_{STAMP}", "", "10", "Numele fisierului, in popup-ul SAP Export as"
    P ws, n, "Export comenzi", "POPUP", "Export as", "TASTE", "TAB*2 ENTER", "", "", "Export to..."
    P ws, n, "Export comenzi", "POPUP", "Save As", "TASTE", "ENTER", "", "30", "Save"
    P ws, n, "Export comenzi", "-", "", "EXPORT", "{NUME_FISIER}_ORDERS_{STAMP};B;COMENZI;Customer", "", "", "Citeste numerele de comanda din coloana B si clientul (prima coloana Customer = Sold-to), inchide exportul. Cu clientul, facturile din V.21 se pun in ordinea comenzilor (VF04 factureaza in ordinea client, apoi comanda)."
    P ws, n, "Export comenzi", "SAP", "SAP Easy Access", "TASTE_PANA_LA", "F3|5", "", "30", "Inapoi cu F3 pana la SAP Easy Access (de obicei 3 apasari); un F3 pierdut se reapasa. Inlocuieste vechii pasi 15-20 (pauza 3 s + F3 F3 F3)"
    P ws, n, "Facturare VF04", "SAP", "SAP Easy Access", "TASTE", "CTRL+/", "", "", "Caseta de comanda"
    P ws, n, "Facturare VF04", "SAP", "SAP Easy Access", "TEXT", "VF04", "", "", ""
    P ws, n, "Facturare VF04", "SAP", "SAP Easy Access", "TASTE", "ENTER", "", "", ""
    P ws, n, "Facturare VF04", "SAP", "Maintain Billing Due List", "TASTE", "CTRL+TAB*6 TAB*2 ENTER", "", "", "Get Variant"
    P ws, n, "Facturare VF04", "POPUP", "Find Variant", "TASTE", "ENTER", "", "", ""
    P ws, n, "Facturare VF04", "SAP", "Maintain Billing Due List", "TASTE", "TAB*7 ENTER", "", "", "Selectie multipla SD Document"
    P ws, n, "Facturare VF04", "-", "", "CLIPBOARD", "{COMENZI}", "", "", "Pune numerele de comanda in clipboard, fara nicio tasta"
    P ws, n, "Facturare VF04", "POPUP", "Multiple Selection for SD Document", "TASTE", "CTRL+TAB TAB*7 ENTER", "", "", "Butonul de incarcare din clipboard"
    P ws, n, "Facturare VF04", "POPUP", "Multiple Selection for SD Document", "ASTEAPTA_SCHIMBARE", "400|800", "", "30", "Inainte: PAUZA 800 ms. Asteapta cat lucreaza SAP"
    P ws, n, "Facturare VF04", "POPUP", "Multiple Selection for SD Document", "TASTE", "F8", "", "", ""
    P ws, n, "Facturare VF04", "POPUP", "Multiple Selection for SD Document", "ASTEAPTA_SCHIMBARE", "200|800", "", "", "Pauza adaugata manual (milisecunde)"
    P ws, n, "Facturare VF04", "POPUP", "Multiple Selection for SD Document", "TASTE", "F8", "", "", "Display Billing List"
    P ws, n, "Facturare VF04", "SAP", "Maintain Billing Due List", "ASTEAPTA_SCHIMBARE", "800|5000", "", "120", "Inainte: PAUZA 5000 ms. Asteapta cat lucreaza SAP  |  Titlul nu se schimba aici, deci astept pe timp. De calibrat"
    P ws, n, "Facturare VF04", "SAP", "Maintain Billing Due List", "TASTE", "F9", "FACTURA", "", "Collective Billing Document"
    P ws, n, "Facturare VF04", "SAP", "Maintain Billing Due List", "ASTEAPTA_SCHIMBARE", "3000|10000", "", "300", "Inainte: PAUZA 10000 ms. Asteapta cat lucreaza SAP  |  Timp pentru facturare. De calibrat"
    P ws, n, "Facturare VF04", "SAP", "SAP Easy Access", "TASTE_PANA_LA", "F3|4", "", "60", "Inapoi cu F3 pana la SAP Easy Access (de obicei 2 apasari). Inlocuieste vechii pasi 35-37"
    P ws, n, "Export facturi V.21", "SAP", "SAP Easy Access", "TASTE", "CTRL+/", "", "", "Caseta de comanda"
    P ws, n, "Export facturi V.21", "SAP", "SAP Easy Access", "TEXT", "V.21", "", "", ""
    P ws, n, "Export facturi V.21", "SAP", "SAP Easy Access", "TASTE", "ENTER", "", "", ""
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "TAB*10", "", "", "Campul de data"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TEXT", "{AZI}", "", "", "DE CONFIRMAT: campul este gol inainte de lipire? - da"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "CTRL+TAB*2 ENTER", "", "", ""
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "ASTEAPTA_SCHIMBARE", "800|3000", "", "120", "Inainte: PAUZA 3000 ms. Asteapta cat lucreaza SAP  |  De calibrat"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "DOWN*50 CTRL+TAB TAB*9 ENTER", "", "", "Selecteaza ultimul VF04 run ca sa putem extrage prin excel numerele de facturi din el"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "ASTEAPTA_SCHIMBARE", "800|3000", "", "120", "Inainte: PAUZA 3000 ms. Asteapta cat lucreaza SAP  |  De calibrat"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "CTRL+TAB TAB*6 ENTER", "", "", "Intra in selectorul de layout-uri"
    P ws, n, "Export facturi V.21", "POPUP", "Choose Layout", "ASTEAPTA_SCHIMBARE", "250|800", "", "30", "Asteapta popup-ul Choose Layout (deschis de pasul 40) sa stea nemiscat"
    P ws, n, "Export facturi V.21", "POPUP", "Choose Layout", "TASTE", "CTRL+TAB UP*1 ENTER", "", "", "Selecteaza layout-ul potrivit: din lista, UP*1 de la layout-ul implicit (L1) la CFBOT, apoi Adopt"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "ASTEAPTA_SCHIMBARE", "250|800", "", "30", "Inainte: PAUZA 800 ms. Asteapta cat lucreaza SAP"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "SHIFT+F10", "", "", "Meniu contextual"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "ASTEAPTA_SCHIMBARE", "250|800", "", "30", "Inainte: PAUZA 800 ms. Asteapta cat lucreaza SAP"
    P ws, n, "Export facturi V.21", "SAP", "Log of Collective Run", "TASTE", "DOWN*8 ENTER", "", "", "Spreadsheet"
    P ws, n, "Export facturi V.21", "POPUP", "Export as", "TEXT", "{NUME_FISIER}_INVOICES_{STAMP}", "", "10", "Numele fisierului, in popup-ul SAP Export as"
    P ws, n, "Export facturi V.21", "POPUP", "Export as", "TASTE", "ENTER", "", "", "Export to... (din notite: nume, Enter, Enter)"
    P ws, n, "Export facturi V.21", "POPUP", "Save As", "TASTE", "ENTER", "", "30", "Save"
    P ws, n, "Export facturi V.21", "-", "", "EXPORT", "{NUME_FISIER}_INVOICES_{STAMP};B;FACTURI", "", "", "DE CONFIRMAT: in ce coloana sunt numerele de factura?"
    P ws, n, "Tichet inchidere", "-", "", "TICHET_INCHIDE", "{FACTURI}", "", "", "Process tickets mode: inchide tichetul deschis la inceput (Resolved, Solved) cu facturile citite, in ordinea comenzilor: Invoice Numbers, comentariul (de doua ori), Resolution notes. In Test nu scrie nimic; in Real cere confirmare (Config ConfirmaTichet). In Process files mode blocul se sare."
    P ws, n, "Export facturi V.21", "SAP", "SAP Easy Access", "TASTE_PANA_LA", "F3|5", "", "30", "Inapoi cu F3 pana la SAP Easy Access (de obicei 3 apasari), ca urmatoarea rulare sa porneasca de acolo. Inlocuieste vechii pasi 58-63"
    P ws, n, "Output VF31", "SAP", "SAP Easy Access", "TASTE", "CTRL+/", "", "", "Caseta de comanda"
    P ws, n, "Output VF31", "SAP", "SAP Easy Access", "TEXT", "VF31", "", "", ""
    P ws, n, "Output VF31", "SAP", "SAP Easy Access", "TASTE", "ENTER", "", "", ""
    P ws, n, "Output VF31", "SAP", "Output from Billing", "TASTE", "CTRL+TAB TAB*2 ENTER", "", "", "Selectie multipla Billing Document"
    P ws, n, "Output VF31", "-", "", "CLIPBOARD", "{FACTURI}", "", "", "Facturile fisierului in clipboard; fara facturi robotul se opreste aici"
    P ws, n, "Output VF31", "POPUP", "Multiple Selection for Billing Document", "TASTE", "CTRL+TAB TAB*8 ENTER", "", "30", "Butonul de incarcare din clipboard"
    P ws, n, "Output VF31", "POPUP", "Multiple Selection for Billing Document", "ASTEAPTA_SCHIMBARE", "500|800", "", "30", "Asteapta incarcarea din clipboard"
    P ws, n, "Output VF31", "POPUP", "Multiple Selection for Billing Document", "TASTE", "F8", "", "", "Execute (o singura apasare)"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "ASTEAPTA_SCHIMBARE", "300|3000", "", "120", "Asteapta lista. DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "TASTE", "F8", "", "", "DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "ASTEAPTA_SCHIMBARE", "300|3000", "", "120", "Asteapta lista dupa F8. DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "TASTE", "CTRL+TAB*4 TAB*2 ENTER", "", "", "DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "TASTE", "CTRL+TAB ENTER", "", "", "DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "Output from Billing", "ASTEAPTA_SCHIMBARE", "3000|10000", "", "300", "Asteapta pana termina procesarea. DE CONFIRMAT: titlul listei"
    P ws, n, "Output VF31", "SAP", "SAP Easy Access", "TASTE_PANA_LA", "F3|5", "", "30", "Inapoi cu F3 pana la SAP Easy Access, ca urmatorul fisier sa porneasca de acolo"
End Sub

Private Sub P(ByVal ws As Worksheet, ByRef n As Long, ByVal bloc As String, ByVal fer As String, ByVal titlu As String, _
              ByVal act As String, ByVal valoare As String, ByVal creeaza As String, _
              ByVal timeoutSec As String, ByVal obs As String)
    n = n + 1
    ws.Cells(RAND_CAP_PASI + n, 1).Resize(1, NR_COL_PASI).Value = _
        Array(n, "DA", bloc, fer, titlu, act, valoare, creeaza, timeoutSec, obs)
End Sub
