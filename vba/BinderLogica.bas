Attribute VB_Name = "BinderLogica"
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
'  BinderLogica - regulile pure ale binder-ului Spares (v3.47), fara
'  obiecte Excel (testate in LibreOffice: tools/test_binder_logica.py):
'  - ce randuri goale se ascund in foile Mark-Up si Quote inainte de PDF
'    (tabelele au formule pana jos: EUR / 0 / #DIV/0! pe fundal colorat);
'  - numele dosarului tichetului (binder-ul final: Ep1Logica.NumeBinderFinal, v3.48);
'  - mesajele instalarii automate de la PORNESTE (v3.92: DependinteGata, MesajDependinte) si fisierul
'    dependinte.ok care spune ca totul e instalat (v3.93: DependinteMarcate).
' =====================================================================

Private Const MU_COL_DESCRIERE As Long = 9     ' Mark-Up: descrierea produsului in I
Private Const MU_RAND_PRODUSE As Long = 17     ' Mark-Up: produsele incep cel tarziu aici
Private Const QU_COL_DESCRIERE As Long = 2     ' Quote: descrierea in B
Private Const QU_RAND_PRODUSE As Long = 14     ' Quote: primul produs
Private Const LUNG_NUME As Long = 120          ' numele dosarului, cel mult
Private Const INTERZISE As String = "\/:*?""<>|"
' v3.93: textul din %LOCALAPPDATA%\RobotSAP\dependinte.ok (binder_spares.py MARCAJ); alt pachet = alt text = o noua verificare
Public Const DEP_MARCAJ As String = "pypdf, Pillow, extract-msg, Tesseract eng"

' Mark-Up: randurile dintre ultimul produs (descriere in I) si randul "Totals" -> "104,105,...". "" = nimic de ascuns.
Public Function RanduriGoaleMarkUp(ByRef V As Variant, ByVal nR As Long) As String
    Dim r As Long, c As Long, tot As Long, ultim As Long, s As String

    For r = 1 To nR
        For c = 1 To UBound(V, 2)
            If StrComp(TextSimplu(V(r, c)), "Totals", vbTextCompare) = 0 Then tot = r: Exit For
        Next c
        If tot > 0 Then Exit For
    Next r
    If tot = 0 Then Exit Function
    For r = MU_RAND_PRODUSE To tot - 1
        If AreValoare(V(r, MU_COL_DESCRIERE)) Then ultim = r
    Next r
    If ultim = 0 Then Exit Function
    For r = ultim + 1 To tot - 1
        s = s & IIf(Len(s) > 0, ",", "") & r
    Next r
    RanduriGoaleMarkUp = s
End Function

' JackR_EP1 (v3.73): foaia Invoice / Credit a formularului "VO Invoice Request Form" e completata?
' V = valorile foii de la A1; se uita in coloana C la Account Number (8), adresa (11-16), Contact (19),
' Net / VAT / Gross (25-27), Text (30-35) si Requested by (44). Amount (24) nu conteaza: foaia Credit
' goala are acolo un text de exemplu (simbolurile monedelor).
Public Function FoaieJackRCompletata(ByRef V As Variant) As Boolean
    Dim r As Variant

    If Not IsArray(V) Then Exit Function
    If UBound(V, 2) < 3 Then Exit Function
    For Each r In Array(8, 11, 12, 13, 14, 15, 16, 19, 25, 26, 27, 30, 31, 32, 33, 34, 35, 44)
        If CLng(r) <= UBound(V, 1) Then
            If AreValoare(V(CLng(r), 3)) Then
                FoaieJackRCompletata = True
                Exit Function
            End If
        End If
    Next r
End Function

' Quote: dupa ultimul produs (descriere in B), randurile care au doar gol / 0 / moneda / #DIV/0!.
Public Function RanduriGoaleQuote(ByRef V As Variant, ByVal nR As Long) As String
    Dim r As Long, ultim As Long, s As String

    For r = QU_RAND_PRODUSE To nR
        If AreValoare(V(r, QU_COL_DESCRIERE)) Then ultim = r
    Next r
    If ultim = 0 Then Exit Function
    For r = ultim + 1 To nR
        If RandFaraContinut(V, r) Then s = s & IIf(Len(s) > 0, ",", "") & r
    Next r
    RanduriGoaleQuote = s
End Function

' "<numar> <titlu>" bun ca nume de dosar Windows: caracterele interzise -> _, spatii stranse, fara punct sau spatiu la sfarsit.
Public Function NumeDosar(ByVal numar As String, ByVal titlu As String) As String
    Dim s As String

    s = Curata(Trim$(numar) & " " & Ep1Logica.TitluFaraSimbol(titlu))
    If Len(s) > LUNG_NUME Then s = Left$(s, LUNG_NUME)
    NumeDosar = FaraCoada(s)
End Function

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' v3.92 (instalarea automata de la PORNESTE): rezultatul scriptului (binder_spares.py dependinte):
' "OK<TAB><instalate acum>", "LIPSA<TAB><ce lipseste><TAB><motive>" sau "EROARE<TAB><mesaj>".
Public Function DependinteGata(ByVal rez As String) As Boolean
    DependinteGata = (CampDependinte(rez, 0) = "OK")
End Function

' v3.93: dependinte.ok ("OK<TAB><DEP_MARCAJ><TAB><data>"), scris de Python cand totul e instalat: PORNESTE nu mai
' verifica nimic la deschiderile urmatoare. Alt text (alta lista de pachete) sau fisier gol = se verifica din nou.
Public Function DependinteMarcate(ByVal text As String) As Boolean
    DependinteMarcate = (Left$(text, Len(DEP_MARCAJ) + 4) = "OK" & Chr$(9) & DEP_MARCAJ & Chr$(9))
End Function

' Ce nu e gata, pe scurt ("" = totul e instalat). motiv = problema din Excel (de ex. Python nu porneste).
Public Function ProblemaDependinte(ByVal rez As String, ByVal motiv As String) As String
    Dim p As String

    If Len(motiv) > 0 Then
        p = motiv
    ElseIf DependinteGata(rez) Then
        p = ""
    ElseIf CampDependinte(rez, 0) = "LIPSA" Then
        p = "lipsesc " & CampDependinte(rez, 1)
        If Len(CampDependinte(rez, 2)) > 0 Then p = p & " (" & CampDependinte(rez, 2) & ")"
    ElseIf CampDependinte(rez, 0) = "EROARE" Then
        p = "verificarea nu a mers: " & CampDependinte(rez, 1)
    Else
        p = "scriptul Python nu a raspuns"
    End If
    ProblemaDependinte = p
End Function

' Randul din Log dupa verificare; la o problema spune si ce nu va merge (rularea merge mai departe).
Public Function MesajDependinte(ByVal rez As String, ByVal motiv As String) As String
    Dim problema As String, lista As String

    problema = ProblemaDependinte(rez, motiv)
    If Len(problema) = 0 Then
        If Len(CampDependinte(rez, 1)) > 0 Then
            MesajDependinte = "INSTALARE AUTOMATA: am instalat " & CampDependinte(rez, 1) & _
                              "; pypdf, Pillow, extract-msg si Tesseract OCR sunt gata"
        Else
            MesajDependinte = "INSTALARE AUTOMATA: pypdf, Pillow, extract-msg si Tesseract OCR sunt deja instalate"
        End If
        Exit Function
    End If
    lista = "pypdf, Pillow, extract-msg, Tesseract"
    If Len(motiv) = 0 And CampDependinte(rez, 0) = "LIPSA" Then lista = CampDependinte(rez, 1)
    MesajDependinte = "INSTALARE AUTOMATA: " & problema & ". Nu vor merge: " & EfectDependinte(lista) & _
                      ". Rularea merge mai departe. Instaleaza manual (GHID, Instalare automata) sau redeschide registrul ca sa reincerce."
End Function

' Ce nu merge fara pachetele din lista (de ex. "Pillow, Tesseract" -> formularele scanate JosefE_EP1).
Public Function EfectDependinte(ByVal lista As String) As String
    Dim l As String, s As String

    l = "," & LCase$(Replace(lista, " ", "")) & ","
    If InStr(l, ",pypdf,") > 0 Then s = "binder-ul si PDF-ul facturii EP1"
    If InStr(l, ",pypdf,") > 0 Or InStr(l, ",pillow,") > 0 Or InStr(l, ",tesseract,") > 0 Then
        s = CuVirgula(s, "formularele scanate JosefE_EP1 (OCR)")
    End If
    If InStr(l, ",extract-msg,") > 0 Then s = CuVirgula(s, "aprobarea RBGA din email in binder")
    If Len(s) = 0 Then s = lista
    EfectDependinte = s
End Function

Private Function CampDependinte(ByVal rez As String, ByVal i As Long) As String
    Dim p() As String

    p = Split(rez & vbTab & vbTab & vbTab, vbTab)
    CampDependinte = Trim$(p(i))
End Function

Private Function CuVirgula(ByVal s As String, ByVal t As String) As String
    If Len(s) > 0 Then CuVirgula = s & ", " & t Else CuVirgula = t
End Function

Private Function Curata(ByVal s As String) As String
    Dim i As Long

    For i = 1 To Len(INTERZISE)
        s = Replace(s, Mid$(INTERZISE, i, 1), "_")
    Next i
    For i = 0 To 31
        s = Replace(s, Chr$(i), " ")
    Next i
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Curata = FaraCoada(Trim$(s))
End Function

Private Function FaraCoada(ByVal s As String) As String
    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop
    FaraCoada = s
End Function

Private Function AreValoare(ByVal v As Variant) As Boolean
    Dim t As String

    If IsError(v) Or IsEmpty(v) Then Exit Function
    t = TextSimplu(v)
    AreValoare = (Len(t) > 0 And t <> "0")
End Function

Private Function RandFaraContinut(ByRef V As Variant, ByVal r As Long) As Boolean
    Dim c As Long, t As String

    For c = 1 To UBound(V, 2)
        If Not IsError(V(r, c)) Then
            t = UCase$(TextSimplu(V(r, c)))
            If Len(t) > 0 And t <> "0" And t <> "GBP" And t <> "EUR" And t <> "#DIV/0!" Then Exit Function
        End If
    Next c
    RandFaraContinut = True
End Function

Private Function TextSimplu(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsNumeric(v) And VarType(v) <> vbString Then
        If CDbl(v) = 0 Then TextSimplu = "0" Else TextSimplu = Trim$(CStr(v))
    Else
        TextSimplu = Trim$(CStr(v))
    End If
End Function
