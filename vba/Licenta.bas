Attribute VB_Name = "Licenta"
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
'  Licenta - blocarea pe calculator (machine-lock) cu cod de activare.
'
'  Pe un calculator neautorizat, robotul REFUZA sa ruleze si arata un
'  "Cod calculator". Proprietarul (care stie parola de proprietar)
'  genereaza din el o "Cheie de activare", pe care o da utilizatorului;
'  acesta o introduce si calculatorul devine autorizat.
'
'  Cum e protectia:
'   - Codul calculator = amprenta hardware (serial volum C:, numele PC,
'     MachineGuid din registru), amestecata cu o functie ireversibila.
'   - Cheia de activare = PRF(secret, Cod calculator). Secretul e generat
'     o data, la activarea protectiei, si stocat ascuns in fisier.
'   - Verificarea: cheia introdusa == PRF(secret, Cod calculator al PC-ului.)
'
'  ATENTIE (sincer): protectia asta tine DOAR impreuna cu parola de cod
'  VBA (Lock project for viewing). E un descurajator puternic, dar NU e
'  de nespart: cine scoate parola VBA poate citi secretul. Pentru cod cu
'  adevarat necitibil e nevoie de un protector comercial nativ.
'
'  Partile pure (PRF, generare/verificare chei, cod calculator din
'  componente) se testeaza fara Excel (tools/test_licenta.py).
'  Citirea amprentei de pe Windows nu se poate testa aici: e defensiva
'  (daca o componenta nu se poate citi, foloseste ce are).
'
'  Comutator de siguranta: in sursa, LICENTA_POSIBILA = True. Un fisier
'  reconstruit din surse porneste NEPROTEJAT (fara secret) pana cand
'  proprietarul apasa "Activeaza protectia". Asa nu te poti bloca singur.
' =====================================================================

' foaia ascunsa cu datele licentei (veryHidden) si foaia-panou vizibila
Private Const FOAIE_DATE As String = "zLicentaDate"
Public Const FOAIE_LICENTA As String = "Licenta"
Private Const XL_VERYHIDDEN As Long = 2      ' xlSheetVeryHidden
Private Const RAND_MASINI As Long = 10      ' de aici in jos: calculatoarele autorizate (cod | cheie | data | nota)

' cheile din foaia de date (coloana A = cheie, B = valoare)
Private Const K_ACTIV As String = "activ"
Private Const K_SECRET As String = "secret"
Private Const K_PAROLA As String = "parola"
Private Const K_SARE As String = "sare"
Private Const K_TITULAR As String = "titular"

Private mBlocat As Boolean
Private mMotiv As String
Private mVerificat As Boolean

' =====================================================================
'  1. Verificarea (la pornire si inainte de rulare)
' =====================================================================

' La deschiderea fisierului. Intoarce True daca rularea e permisa.
' Daca protectia nu e activata, e mereu permisa.
Public Function VerificaLicenta() As Boolean
    Dim ws As Worksheet
    Dim cod As String
    Dim nrErr As Long, descr As String
    Dim activConfirmat As Boolean

    mBlocat = False
    mMotiv = ""
    mVerificat = True
    On Error GoTo Esec
    If Not LICENTA_POSIBILA() Then
        VerificaLicenta = True
        Exit Function
    End If
    Set ws = FoaieDate(False)
    If ws Is Nothing Then
        VerificaLicenta = True                       ' protectia nu a fost activata niciodata
        Exit Function
    End If
    If UCase$(Valoare(ws, K_ACTIV)) <> "DA" Then
        VerificaLicenta = True
        Exit Function
    End If
    activConfirmat = True

    cod = CodCalculator()
    If MasinaAutorizata(ws, cod) Then
        VerificaLicenta = True
        Exit Function
    End If

    mBlocat = True
    mMotiv = "Robot SAP este licentiat (c) " & Titular(ws) & " si ruleaza doar pe calculatoarele autorizate." & vbCrLf & vbCrLf & _
             "Acest calculator NU este autorizat." & vbCrLf & _
             "Cod calculator:   " & cod & vbCrLf & vbCrLf & _
             "Trimite acest cod proprietarului ca sa primesti o cheie de activare, " & _
             "apoi deschide foaia " & FOAIE_LICENTA & " si apasa ""Autorizeaza acest calculator""."
    VerificaLicenta = False
    Exit Function

Esec:
    nrErr = Err.Number: descr = Err.Description
    If activConfirmat Then
        ' protectia e activa: o eroare nu are voie sa deschida accesul (altfel s-ar
        ' putea ocoli provocand eroarea). Proprietarul se poate reautoriza oricand.
        mBlocat = True
        mMotiv = "Nu am putut verifica licenta acestui calculator (" & descr & ")." & vbCrLf & vbCrLf & _
                 "Deschide foaia " & FOAIE_LICENTA & " si apasa ""Autorizeaza acest calculator"" " & _
                 "(cheia de activare sau parola de proprietar)."
        VerificaLicenta = False
    Else
        ' inainte sa stim ca protectia e activa (de ex. foaia de date nu se poate citi):
        ' nu bloca un fisier neprotejat din cauza unei erori
        mBlocat = False
        VerificaLicenta = True
    End If
End Function

Public Function EsteBlocat() As Boolean
    If Not mVerificat Then VerificaLicenta
    EsteBlocat = mBlocat
End Function

Public Function MesajBlocat() As String
    MesajBlocat = mMotiv
End Function

' Comutator de siguranta. Il poti pune pe False in sursa ca sa dezactivezi
' cu totul blocarea pe calculator la urmatorul build.
Public Function LICENTA_POSIBILA() As Boolean
    LICENTA_POSIBILA = True
End Function

' =====================================================================
'  2. Amprenta calculatorului (Windows) -> Cod calculator
'     Partea asta nu se poate testa aici; e defensiva.
' =====================================================================
Public Function CodCalculator() As String
    CodCalculator = LicentaLogica.CodCalculatorDin(SerialVolum(), NumeCalculator(), MachineGuid())
End Function

Private Function SerialVolum() As String
    Dim fso As Object
    Dim unitate As String

    On Error Resume Next
    unitate = Left$(Environ$("SystemDrive") & "C:", 2)
    If Len(unitate) < 2 Then unitate = "C:"
    Set fso = CreateObject("Scripting.FileSystemObject")
    SerialVolum = CStr(fso.GetDrive(unitate).SerialNumber)
End Function

Private Function NumeCalculator() As String
    On Error Resume Next
    NumeCalculator = Environ$("COMPUTERNAME")
    If Len(NumeCalculator) = 0 Then NumeCalculator = Environ$("USERDOMAIN")
End Function

Private Function MachineGuid() As String
    On Error Resume Next
    MachineGuid = CreateObject("WScript.Shell").RegRead("HKLM\SOFTWARE\Microsoft\Cryptography\MachineGuid")
End Function

' =====================================================================
'  5. Stocarea (foaie veryHidden)
' =====================================================================
Private Function FoaieDate(ByVal creeaza As Boolean) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOAIE_DATE)
    On Error GoTo 0
    If ws Is Nothing And creeaza Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = FOAIE_DATE
        ws.Cells(RAND_MASINI - 1, 1).Value = "Cod calculator"
        ws.Cells(RAND_MASINI - 1, 2).Value = "Cheie"
        ws.Cells(RAND_MASINI - 1, 3).Value = "Autorizat la"
        ws.Cells(RAND_MASINI - 1, 4).Value = "Nota"
    End If
    If Not ws Is Nothing Then
        If ws.Visible <> XL_VERYHIDDEN Then
            On Error Resume Next
            ws.Visible = XL_VERYHIDDEN          ' cu structura protejata nu se poate: nu e grav
            On Error GoTo 0
        End If
    End If
    Set FoaieDate = ws
End Function

Private Function Valoare(ByVal ws As Worksheet, ByVal cheie As String) As String
    Dim r As Long

    For r = 1 To RAND_MASINI - 2
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), cheie, vbTextCompare) = 0 Then
            Valoare = Trim$(CStr(ws.Cells(r, 2).Value))
            Exit Function
        End If
    Next r
End Function

Private Sub SeteazaValoare(ByVal ws As Worksheet, ByVal cheie As String, ByVal val As String)
    Dim r As Long, gol As Long

    gol = 0
    For r = 1 To RAND_MASINI - 2
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), cheie, vbTextCompare) = 0 Then
            ws.Cells(r, 2).Value = val
            Exit Sub
        End If
        If gol = 0 And Len(Trim$(CStr(ws.Cells(r, 1).Value))) = 0 Then gol = r
    Next r
    If gol = 0 Then gol = 1
    ws.Cells(gol, 1).Value = cheie
    ws.Cells(gol, 2).Value = val
End Sub

Private Function Titular(ByVal ws As Worksheet) As String
    Titular = Valoare(ws, K_TITULAR)
    If Len(Titular) = 0 Then Titular = "Iulian Petcu"
End Function

Private Function MasinaAutorizata(ByVal ws As Worksheet, ByVal cod As String) As Boolean
    Dim r As Long, ultim As Long
    Dim secret As String, codR As String, cheieR As String

    secret = Valoare(ws, K_SECRET)
    If Len(secret) = 0 Then Exit Function
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = RAND_MASINI To ultim
        codR = Trim$(CStr(ws.Cells(r, 1).Value))
        cheieR = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(codR) > 0 Then
            ' acceptata doar daca si codul e al acestui PC si cheia verifica
            If LicentaLogica.Normalizeaza(codR) = LicentaLogica.Normalizeaza(cod) And LicentaLogica.VerificaPereche(secret, cod, cheieR) Then
                MasinaAutorizata = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub AdaugaMasina(ByVal ws As Worksheet, ByVal cod As String, ByVal cheie As String, ByVal nota As String)
    Dim r As Long

    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < RAND_MASINI Then r = RAND_MASINI
    ws.Cells(r, 1).Value = cod
    ws.Cells(r, 2).Value = cheie
    ws.Cells(r, 3).Value = Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Cells(r, 4).Value = nota
End Sub

' =====================================================================
'  6. Actiunile (de pe foaia-panou Licenta)
' =====================================================================

' Proprietarul porneste protectia: parola de proprietar + secret nou +
' autorizeaza calculatorul curent.
Public Sub ActiveazaProtectia()
    Dim ws As Worksheet
    Dim p1 As String, p2 As String, titular As String, cod As String
    Dim nrErr As Long, descr As String

    If Not Avertisment() Then Exit Sub
    Set ws = FoaieDate(False)
    If Not ws Is Nothing Then
        If UCase$(Valoare(ws, K_ACTIV)) = "DA" Then
            MsgBox "Protectia este deja activata pe acest fisier.", vbInformation, "Robot SAP - licenta"
            Exit Sub
        End If
    End If

    titular = Trim$(InputBox("ACTIVARE PROTECTIE PE CALCULATOR" & vbCrLf & vbCrLf & _
                             "Numele titularului licentei (apare in mesaje):", "Robot SAP - licenta", "Iulian Petcu"))
    If Len(titular) = 0 Then Exit Sub
    p1 = InputBox("Alege o PAROLA DE PROPRIETAR." & vbCrLf & vbCrLf & _
                  "Cu ea autorizezi calculatoare si generezi chei de activare." & vbCrLf & _
                  "NU o uita: fara ea nu mai poti autoriza calculatoare noi.", "Robot SAP - licenta")
    If Len(p1) = 0 Then Exit Sub
    p2 = InputBox("Scrie din nou parola de proprietar:", "Robot SAP - licenta")
    If StrComp(p1, p2, vbBinaryCompare) <> 0 Then
        MsgBox "Parolele nu coincid. Nu am activat nimic.", vbExclamation, "Robot SAP - licenta"
        Exit Sub
    End If

    On Error GoTo Eroare
    Set ws = FoaieDate(True)
    SeteazaValoare ws, K_TITULAR, titular
    SeteazaValoare ws, K_SARE, SareNoua()
    SeteazaValoare ws, K_PAROLA, HashParola(ws, p1)
    SeteazaValoare ws, K_SECRET, SecretNou()
    SeteazaValoare ws, K_ACTIV, "DA"

    cod = CodCalculator()
    AdaugaMasina ws, cod, LicentaLogica.CheiePentru(Valoare(ws, K_SECRET), cod), "proprietar (activare)"
    mBlocat = False
    AsiguraPanou
    MsgBox "Protectia este ACTIVA." & vbCrLf & vbCrLf & _
           "Acest calculator (" & cod & ") e autorizat." & vbCrLf & vbCrLf & _
           "De acum, fisierul distribuit altcuiva nu ruleaza pe calculatorul lui pana nu ii dai o cheie de activare " & _
           "(foaia " & FOAIE_LICENTA & " -> ""Genereaza cheie"")." & vbCrLf & vbCrLf & _
           "IMPORTANT: pune si parola de cod VBA (Alt+F11 -> Tools -> VBAProject Properties -> Protection), " & _
           "altfel protectia se ocoleste usor.", vbInformation, "Robot SAP - licenta"
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    MsgBox "Nu am putut activa protectia: " & descr, vbExclamation, "Robot SAP - licenta"
End Sub

' Pe un calculator nou: autorizare cu cheia de la proprietar SAU, daca esti
' chiar proprietarul, direct cu parola de proprietar.
Public Sub AutorizeazaCalculatorul()
    Dim ws As Worksheet
    Dim cod As String, raspuns As String, secret As String

    Set ws = FoaieDate(False)
    If ws Is Nothing Then
        MsgBox "Protectia nu e activata pe acest fisier.", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If
    If UCase$(Valoare(ws, K_ACTIV)) <> "DA" Then
        MsgBox "Protectia nu e activata pe acest fisier.", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If
    cod = CodCalculator()
    secret = Valoare(ws, K_SECRET)
    If MasinaAutorizata(ws, cod) Then
        MsgBox "Acest calculator (" & cod & ") este deja autorizat.", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If

    raspuns = Trim$(InputBox("AUTORIZARE CALCULATOR" & vbCrLf & vbCrLf & _
                             "Cod calculator:   " & cod & vbCrLf & vbCrLf & _
                             "Introdu CHEIA DE ACTIVARE primita de la proprietar." & vbCrLf & _
                             "(Daca esti proprietarul, poti scrie in loc parola de proprietar.)", _
                             "Robot SAP - licenta"))
    If Len(raspuns) = 0 Then Exit Sub

    If LicentaLogica.VerificaPereche(secret, cod, raspuns) Then
        AdaugaMasina ws, cod, LicentaLogica.Normalizeaza(LicentaLogica.CheiePentru(secret, cod)), "cheie de activare"
        mBlocat = False
        AsiguraPanou
        MsgBox "Calculator autorizat. Poti folosi robotul." & vbCrLf & "Salveaza fisierul (Ctrl+S).", vbInformation, "Robot SAP - licenta"
    ElseIf VerificaParola(ws, raspuns) Then
        AdaugaMasina ws, cod, LicentaLogica.CheiePentru(secret, cod), "proprietar (parola)"
        mBlocat = False
        AsiguraPanou
        MsgBox "Calculator autorizat (ca proprietar). Salveaza fisierul (Ctrl+S).", vbInformation, "Robot SAP - licenta"
    Else
        MsgBox "Cheia (sau parola) nu este corecta pentru acest calculator." & vbCrLf & _
               "Verifica sa fie exact cheia data pentru codul:   " & cod, vbExclamation, "Robot SAP - licenta"
    End If
End Sub

' Proprietarul: din codul calculator al clientului -> cheia de activare.
Public Sub GenereazaCheie()
    Dim ws As Worksheet
    Dim secret As String, codClient As String, cheie As String

    Set ws = FoaieDate(False)
    If ws Is Nothing Then
        MsgBox "Protectia nu e activata. Apasa intai ""Activeaza protectia"".", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If
    secret = Valoare(ws, K_SECRET)
    If Len(secret) = 0 Then
        MsgBox "Protectia nu e activata.", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If
    If Not CereParola(ws, "Genereaza cheie de activare") Then Exit Sub

    codClient = Trim$(InputBox("GENEREAZA CHEIE DE ACTIVARE" & vbCrLf & vbCrLf & _
                               "Lipeste CODUL CALCULATOR primit de la utilizator:", "Robot SAP - licenta"))
    If Len(LicentaLogica.Normalizeaza(codClient)) = 0 Then Exit Sub
    cheie = LicentaLogica.CheiePentru(secret, codClient)
    MsgBox "Cheie de activare pentru codul" & vbCrLf & "   " & codClient & vbCrLf & vbCrLf & _
           "   " & cheie & vbCrLf & vbCrLf & "Trimite-i utilizatorului DOAR aceasta cheie.", vbInformation, "Robot SAP - licenta"
End Sub

' Proprietarul: administrare (lista, stergere PC, schimba parola, pregateste
' copie pentru distributie, dezactiveaza).
Public Sub Administrare()
    Dim ws As Worksheet
    Dim r As String

    Set ws = FoaieDate(False)
    If ws Is Nothing Then
        MsgBox "Protectia nu e activata.", vbInformation, "Robot SAP - licenta"
        Exit Sub
    End If
    If Not CereParola(ws, "Administrare licenta") Then Exit Sub

    r = Trim$(InputBox("ADMINISTRARE LICENTA (proprietar)" & vbCrLf & vbCrLf & _
                       "1 - Vezi calculatoarele autorizate" & vbCrLf & _
                       "2 - Sterge un calculator autorizat" & vbCrLf & _
                       "3 - Schimba parola de proprietar" & vbCrLf & _
                       "4 - Pregateste copie pentru distributie (sterge toate autorizarile)" & vbCrLf & _
                       "5 - Dezactiveaza protectia" & vbCrLf & vbCrLf & "Scrie numarul:", "Robot SAP - licenta"))
    Select Case r
        Case "1": AdminLista ws
        Case "2": AdminSterge ws
        Case "3": AdminParola ws
        Case "4": AdminDistributie ws
        Case "5": AdminDezactiveaza ws
    End Select
    AsiguraPanou
End Sub

Private Sub AdminLista(ByVal ws As Worksheet)
    Dim r As Long, ultim As Long, s As String, n As Long

    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = RAND_MASINI To ultim
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            n = n + 1
            s = s & n & ".  " & ws.Cells(r, 1).Value & "   (" & ws.Cells(r, 3).Value & " - " & ws.Cells(r, 4).Value & ")" & vbCrLf
        End If
    Next r
    MsgBox IIf(n = 0, "Niciun calculator autorizat.", "Calculatoare autorizate:" & vbCrLf & vbCrLf & s), vbInformation, "Robot SAP - licenta"
End Sub

Private Sub AdminSterge(ByVal ws As Worksheet)
    Dim cod As String, r As Long, ultim As Long

    cod = Trim$(InputBox("Codul calculatorului de sters (din lista):", "Robot SAP - licenta"))
    If Len(LicentaLogica.Normalizeaza(cod)) = 0 Then Exit Sub
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = RAND_MASINI To ultim
        If LicentaLogica.Normalizeaza(CStr(ws.Cells(r, 1).Value)) = LicentaLogica.Normalizeaza(cod) Then
            ws.Rows(r).Delete
            MsgBox "Sters.", vbInformation, "Robot SAP - licenta"
            Exit Sub
        End If
    Next r
    MsgBox "Nu am gasit codul in lista.", vbExclamation, "Robot SAP - licenta"
End Sub

Private Sub AdminParola(ByVal ws As Worksheet)
    Dim p1 As String, p2 As String

    p1 = InputBox("Noua parola de proprietar:", "Robot SAP - licenta")
    If Len(p1) = 0 Then Exit Sub
    p2 = InputBox("Scrie din nou:", "Robot SAP - licenta")
    If StrComp(p1, p2, vbBinaryCompare) <> 0 Then
        MsgBox "Parolele nu coincid.", vbExclamation, "Robot SAP - licenta"
        Exit Sub
    End If
    SeteazaValoare ws, K_SARE, SareNoua()
    SeteazaValoare ws, K_PAROLA, HashParola(ws, p1)
    MsgBox "Parola de proprietar a fost schimbata.", vbInformation, "Robot SAP - licenta"
End Sub

Private Sub AdminDistributie(ByVal ws As Worksheet)
    Dim r As Long, ultim As Long

    If MsgBox("Sterg toate autorizarile, ca sa faci o copie de distribuit?" & vbCrLf & vbCrLf & _
              "Copia nu va rula pe niciun calculator pana nu dai o cheie de activare. " & _
              "ACEST fisier va trebui si el reautorizat (cu parola de proprietar).", _
              vbYesNo + vbDefaultButton2 + vbExclamation, "Robot SAP - licenta") <> vbYes Then Exit Sub
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = ultim To RAND_MASINI Step -1
        ws.Rows(r).Delete
    Next r
    MsgBox "Gata. Salveaza aceasta copie cu alt nume si distribuie-o. " & _
           "Pe fisierul tau de lucru, reautorizeaza-ti calculatorul (Autorizeaza acest calculator -> parola de proprietar).", _
           vbInformation, "Robot SAP - licenta"
End Sub

Private Sub AdminDezactiveaza(ByVal ws As Worksheet)
    If MsgBox("Dezactivez blocarea pe calculator? Fisierul va rula pe orice calculator." & vbCrLf & _
              "(Datele raman; poti reactiva.)", vbYesNo + vbDefaultButton2, "Robot SAP - licenta") <> vbYes Then Exit Sub
    SeteazaValoare ws, K_ACTIV, "NU"
    mBlocat = False
    MsgBox "Blocarea pe calculator e dezactivata. Protectia juridica (copyright, licenta) ramane.", vbInformation, "Robot SAP - licenta"
End Sub

' =====================================================================
'  7. Foaia-panou Licenta (vizibila)
' =====================================================================
Public Sub Deschide()
    AsiguraPanou
    ThisWorkbook.Worksheets(FOAIE_LICENTA).Activate
End Sub

Public Function AsiguraPanou() As Worksheet
    Dim ws As Worksheet, wd As Worksheet
    Dim activ As Boolean, autorizat As Boolean
    Dim stare As String, cod As String

    Set ws = Foi.FoaieSauNoua(FOAIE_LICENTA)
    Set wd = FoaieDate(False)
    activ = False
    If Not wd Is Nothing Then activ = (UCase$(Valoare(wd, K_ACTIV)) = "DA")

    On Error Resume Next
    cod = CodCalculator()
    On Error GoTo 0
    If activ Then autorizat = MasinaAutorizata(wd, cod)

    FormateazaPanou ws
    If Not activ Then
        stare = Sym(9888) & "Protectia pe calculator nu este activata. Fisierul ruleaza pe orice calculator."
        ws.Range("C8").Font.Color = CUL_AMBRA_TEXT
    ElseIf autorizat Then
        stare = Sym(10004) & "Protectie ACTIVA. Acest calculator este autorizat."
        ws.Range("C8").Font.Color = CUL_VERDE_TEXT
    Else
        stare = Sym(10006) & "Protectie ACTIVA. Acest calculator NU este autorizat - cere o cheie de activare."
        ws.Range("C8").Font.Color = CUL_ROSU_TEXT
    End If
    ws.Range("C8").Value = stare
    ws.Range("C10").Value = "Cod calculator (al acestui PC):"
    ws.Range("C11").Value = cod
    Set AsiguraPanou = ws
End Function

Private Sub FormateazaPanou(ByVal ws As Worksheet)
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Tema.StergeForme ws
    ws.Cells.Clear
    ws.Cells.Font.Name = FONT_UI
    ws.Cells.Font.Size = 10
    ws.Cells.Font.Color = CUL_TEXT
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 2
    ws.Columns("C:G").ColumnWidth = 20

    Tema.Banner ws, 7, "LICENTA  -  blocare pe calculator", _
        "Robot SAP ruleaza doar pe calculatoarele autorizate de proprietar. (C) 2026 Iulian Petcu."
    ws.Range("C11").Font.Bold = True
    ws.Range("C11").Font.Size = 12

    ws.Range("C14").Value = "Proprietar:"
    ws.Range("C14").Font.Bold = True
    Tema.ButonInZona ws, "licActiv", Sym(9673) & "Activeaza protectia", "Licenta.ActiveazaProtectia", ws.Range("C15:D15"), CUL_VERDE, CUL_ALB, 10
    Tema.ButonInZona ws, "licGen", Sym(9654) & "Genereaza cheie", "Licenta.GenereazaCheie", ws.Range("E15:F15"), CUL_ACCENT, CUL_ALB, 10
    Tema.ButonInZona ws, "licAdmin", Sym(9881) & "Administrare", "Licenta.Administrare", ws.Range("G15"), CUL_NAVY, CUL_ALB, 10

    ws.Range("C18").Value = "Pe un calculator nou:"
    ws.Range("C18").Font.Bold = True
    Tema.ButonInZona ws, "licAut", Sym(9873) & "Autorizeaza acest calculator", "Licenta.AutorizeazaCalculatorul", ws.Range("C19:E19"), CUL_ACCENT, CUL_ALB, 10
    Tema.ButonInZona ws, "licPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", ws.Range("G19"), CUL_GRI, CUL_TEXT, 10

    With ws.Range("C22:G25")
        .Merge
        .Value = "ATENTIE: blocarea pe calculator tine doar impreuna cu parola de cod VBA " & _
                 "(Alt+F11 -> Tools -> VBAProject Properties -> Protection -> Lock project for viewing). " & _
                 "Fara ea, protectia se ocoleste usor. Protectia care tine juridic e copyright-ul si LICENTA.md. " & _
                 "Pastreaza o copie neprotejata si parola de proprietar la loc sigur."
        .WrapText = True
        .Font.Color = CUL_SLATE
        .Font.Size = 9
        .VerticalAlignment = xlTop
    End With
    ws.Range("C8").Font.Bold = True
    ws.Range("C8").Font.Size = 11
    ws.Tab.Color = CUL_ROSU
    Tema.AspectFereastra ws, 5, 0
    Application.ScreenUpdating = ecran
End Sub

' =====================================================================
'  8. Parola de proprietar (hash cu sare)
' =====================================================================
Private Function HashParola(ByVal ws As Worksheet, ByVal parola As String) As String
    HashParola = LicentaLogica.Prf("parola-proprietar", Valoare(ws, K_SARE) & "|" & parola)
End Function

Private Function VerificaParola(ByVal ws As Worksheet, ByVal parola As String) As Boolean
    VerificaParola = (Len(Valoare(ws, K_PAROLA)) > 0 And LicentaLogica.Normalizeaza(HashParola(ws, parola)) = LicentaLogica.Normalizeaza(Valoare(ws, K_PAROLA)))
End Function

Private Function CereParola(ByVal ws As Worksheet, ByVal titlu As String) As Boolean
    Dim p As String

    p = InputBox(titlu & vbCrLf & vbCrLf & "Parola de proprietar:", "Robot SAP - licenta")
    If Len(p) = 0 Then Exit Function
    If VerificaParola(ws, p) Then
        CereParola = True
    Else
        MsgBox "Parola de proprietar gresita.", vbExclamation, "Robot SAP - licenta"
    End If
End Function

Private Function Avertisment() As Boolean
    Avertisment = (MsgBox("Activezi blocarea pe calculator?" & vbCrLf & vbCrLf & _
                          "Dupa activare, fisierul ruleaza DOAR pe calculatoarele pe care le autorizezi tu." & vbCrLf & _
                          "Ai nevoie de o parola de proprietar (nu o uita).", _
                          vbOKCancel + vbQuestion, "Robot SAP - licenta") = vbOK)
End Function

Private Function SecretNou() As String
    SecretNou = SirAleator(40)
End Function

Private Function SareNoua() As String
    SareNoua = SirAleator(16)
End Function

Private Function SirAleator(ByVal n As Long) As String
    Const A As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567"
    Dim i As Long, s As String

    Randomize
    For i = 1 To n
        s = s & Mid$(A, Int(Rnd() * Len(A)) + 1, 1)
    Next i
    ' plus timp, ca sa nu depinda doar de Rnd
    SirAleator = s & LicentaLogica.Normalizeaza(LicentaLogica.Prf(CStr(Timer) & CStr(Now), s))
End Function

Private Function Sym(ByVal cod As Long) As String
    Sym = Tema.Sym(cod)
End Function
