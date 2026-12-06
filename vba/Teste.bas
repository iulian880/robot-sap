Attribute VB_Name = "Teste"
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
'  Teste pentru etapa 2. Niciun test nu trimite taste catre SAP.
'
'    Test1_Clipboard   - scriere si citire din clipboard
'    Test2_Notepad     - taste + lipire + copiere, intr-un Notepad nou
'    Test3_Oprire      - oprirea de urgenta (Pause sau coltul ecranului)
'    Test4_SapCitire   - gaseste fereastra SAP si ii citeste titlul
'    Test5_AsteaptaSchimbare - verifica ASTEAPTA_SCHIMBARE intr-un Notepad
'    Test6_TastareText - tastarea directa a textului (fara clipboard), in Notepad
'
'  Inainte de teste ruleaza o data PregatesteFisier.
' =====================================================================

Public Sub Test1_Clipboard()
    Dim text As String
    Dim nr As Long, descr As String

    On Error GoTo Eroare

    text = "Linia 1" & vbTab & "coloana 2" & vbCrLf & _
           "Diacritice: " & ChrW$(259) & ChrW$(226) & ChrW$(238) & ChrW$(537) & ChrW$(539)

    Clipboard.Pune text
    If Clipboard.Citeste() <> text Then
        Raporteaza "Test1_Clipboard", False, "Textul citit difera de cel scris."
        Exit Sub
    End If

    Clipboard.Goleste
    If Len(Clipboard.Citeste()) <> 0 Then
        Raporteaza "Test1_Clipboard", False, "Clipboardul nu s-a golit."
        Exit Sub
    End If

    Raporteaza "Test1_Clipboard", True, "Scriere, citire si golire in regula."
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    Raporteaza "Test1_Clipboard", False, descr
End Sub

' ---------------------------------------------------------------------
Public Sub Test2_Notepad()
    Dim h As LongPtr
    Dim text As String, citit As String
    Dim nr As Long, descr As String

    On Error GoTo Eroare

    Tastatura.AsteaptaModificatoriLiberi

    text = "Robot 123" & vbTab & "a" & ChrW$(259) & ChrW$(238) & ChrW$(537) & ChrW$(539) & " ok"

    Shell "notepad.exe", vbNormalFocus
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 15)
    Jurnal.Scrie "Test2_Notepad", "Notepad deschis"

    ' document nou, ca sa nu scriu peste un text deja existent
    Tastatura.ApasaTaste "CTRL+N", h
    Sleep 800
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 10)

    Clipboard.Pune text
    Tastatura.ApasaTaste "CTRL+V", h
    Sleep 400

    Clipboard.Goleste
    Tastatura.ApasaTaste "CTRL+A CTRL+C", h
    citit = Clipboard.AsteaptaText(5)

    If citit = text Then
        Raporteaza "Test2_Notepad", True, "Textul lipit si cel copiat inapoi sunt identice. Poti inchide Notepad fara salvare."
    Else
        Raporteaza "Test2_Notepad", False, "Am lipit [" & text & "] dar am citit inapoi [" & citit & "]"
    End If
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    Raporteaza "Test2_Notepad", False, descr
End Sub

' ---------------------------------------------------------------------
Public Sub Test3_Oprire()
    Dim t0 As Double
    Dim nr As Long, descr As String

    If MsgBox("Dupa OK ai 20 de secunde." & vbCrLf & _
              "Apasa tasta Pause SAU du mouse-ul in coltul din stanga-sus al ecranului principal.", _
              vbOKCancel + vbInformation, "Test3_Oprire") <> vbOK Then Exit Sub

    On Error GoTo Eroare

    t0 = Cronometru()
    Do While Cronometru() - t0 < 20
        Tastatura.VerificaOprire
        DoEvents
        Sleep 50
    Loop

    Raporteaza "Test3_Oprire", False, "Nu am detectat nicio oprire in 20 de secunde."
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    If nr = ERR_OPRIRE Then
        Raporteaza "Test3_Oprire", True, descr
    Else
        Raporteaza "Test3_Oprire", False, descr
    End If
End Sub

' ---------------------------------------------------------------------
'  Doar citeste: aduce SAP in prim-plan si ii noteaza clasa si titlul.
' ---------------------------------------------------------------------
Public Sub Test4_SapCitire()
    Dim h As LongPtr
    Dim descriere As String
    Dim nr As Long, descr As String

    On Error GoTo Eroare

    ' SID-ul copiat de la alt sistem (de ex. PHL la un sistem PPT): il propune pe cel deschis
    SapNavigare.OferaSid
    h = SapNavigare.ActiveazaSap()
    Sleep 500
    descriere = DescrieFereastra(h)
    Jurnal.Scrie "Test4_SapCitire", "SAP in prim-plan"

    Raporteaza "Test4_SapCitire", True, "Am gasit o singura fereastra SAP: " & descriere
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    Raporteaza "Test4_SapCitire", False, descr
End Sub

' ---------------------------------------------------------------------
'  Test5: verifica ASTEAPTA_SCHIMBARE pe acest calculator, intr-un Notepad
'  nou (fara SAP). 1) lipeste un text: schimbarea trebuie observata;
'  2) nu apasa nimic: trebuie sa treaca pe pauza de rezerva (1,5 s).
' ---------------------------------------------------------------------
Public Sub Test5_AsteaptaSchimbare()
    Dim h As LongPtr
    Dim stare1 As String, stare2 As String
    Dim descriere1 As String, descriere2 As String
    Dim nr As Long, descr As String

    On Error GoTo Eroare

    Tastatura.AsteaptaModificatoriLiberi
    Shell "notepad.exe", vbNormalFocus
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 15)
    Tastatura.ApasaTaste "CTRL+N", h
    Sleep 800
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 10)

    ' 1. schimbare: amprenta se ia chiar inainte de CTRL+V
    ' doar cifre: verificarea ortografica din Notepad nu le subliniaza mai tarziu
    Clipboard.Pune "0123456789 0123456789 0123456789 0123456789" & vbCrLf & _
                   "1111111111 2222222222 3333333333 4444444444" & vbCrLf & _
                   "5555555555 6666666666 7777777777 8888888888"
    SapNavigare.CereAmprenta True
    Tastatura.ApasaTaste "CTRL+V", h
    stare1 = SapNavigare.AsteaptaSchimbare(h, 500, 0, 10, descriere1)

    ' 2. nicio tasta: nu trebuie sa vada nicio schimbare
    SapNavigare.CereAmprenta True
    SapNavigare.RetineAmprenta h
    stare2 = SapNavigare.AsteaptaSchimbare(h, 500, 1500, 10, descriere2)

    Jurnal.Scrie "Test5", "1) " & descriere1 & "  |  2) " & descriere2
    If stare1 = "liniste" And stare2 = "rezerva" Then
        Raporteaza "Test5_AsteaptaSchimbare", True, "1) " & descriere1 & vbCrLf & "2) " & descriere2 & vbCrLf & vbCrLf & _
                   "Poti inchide Notepad fara salvare."
    Else
        Raporteaza "Test5_AsteaptaSchimbare", False, "Asteptat: 1) liniste, 2) rezerva." & vbCrLf & _
                   "Primit: 1) " & stare1 & ": " & descriere1 & vbCrLf & "2) " & stare2 & ": " & descriere2
    End If
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    Raporteaza "Test5_AsteaptaSchimbare", False, descr
End Sub

' ---------------------------------------------------------------------
'  Test6: tastarea directa (TextPrinTaste = DA) pe acest calculator, intr-un
'  Notepad nou: tasteaza un text cu /, \, :, diacritice, litere mari si mici,
'  il copiaza inapoi (CTRL+A CTRL+C) si compara. Cuvintele au cifre in ele,
'  ca Notepad sa nu le corecteze automat.
' ---------------------------------------------------------------------
Public Sub Test6_TastareText()
    Dim h As LongPtr
    Dim text As String, citit As String, lente As String
    Dim t As Double, durata As Double
    Dim nr As Long, descr As String

    On Error GoTo Eroare

    Tastatura.AsteaptaModificatoriLiberi
    text = "/n/RB4R/SD_SO_CR C:\Test1\Dosar2\x_1" & ChrW$(259) & ChrW$(226) & ChrW$(238) & ChrW$(537) & ChrW$(539) & _
           "2" & ChrW$(258) & ChrW$(194) & ChrW$(206) & ChrW$(536) & ChrW$(538) & "3.xlsx 11.11.2026 V.21 {7}"

    Shell "notepad.exe", vbNormalFocus
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 15)
    Tastatura.ApasaTaste "CTRL+N", h
    Sleep 800
    h = SapNavigare.AsteaptaFereastra("Notepad", "", 10)

    Jurnal.PreiaLente
    t = Cronometru()
    If Not Tastatura.TasteazaText(text, h) Then
        Raporteaza "Test6_TastareText", False, "Windows nu accepta tastarea directa aici. Pune TextPrinTaste = NU in Config."
        Exit Sub
    End If
    durata = Cronometru() - t
    Sleep 400

    Clipboard.Goleste
    Tastatura.ApasaTaste "CTRL+A CTRL+C", h
    citit = Clipboard.AsteaptaText(5)
    lente = Jurnal.PreiaLente()

    If citit = text Then
        Raporteaza "Test6_TastareText", True, "Am tastat " & Len(text) & " caractere in " & Format$(durata, "0.00") & _
                   " s, fara clipboard, si am citit inapoi exact acelasi text." & _
                   IIf(Len(lente) > 0, vbCrLf & "LENT: " & lente, "") & vbCrLf & vbCrLf & _
                   "Poti inchide Notepad fara salvare."
    Else
        Raporteaza "Test6_TastareText", False, "Am tastat [" & text & "] dar am citit inapoi [" & citit & "]." & vbCrLf & _
                   "Daca diferenta vine de la corectarea automata din Notepad, testul nu spune nimic despre SAP; " & _
                   "altfel pune TextPrinTaste = NU in Config."
    End If
    Exit Sub

Eroare:
    nr = Err.Number: descr = Err.Description
    Raporteaza "Test6_TastareText", False, descr
End Sub

' ---------------------------------------------------------------------
Private Sub Raporteaza(ByVal nume As String, ByVal reusit As Boolean, ByVal mesaj As String)
    Dim rezultat As String

    If reusit Then
        rezultat = "REUSIT"
    Else
        rezultat = "ESUAT"
    End If

    Jurnal.Scrie nume, rezultat & ": " & mesaj

    ' incerc sa readuc Excelul in fata; daca nu reuseste, mesajul
    ' ramane in bara de activitati
    On Error Resume Next
    AppActivate Application.Caption
    On Error GoTo 0

    MsgBox nume & ": " & rezultat & vbCrLf & vbCrLf & mesaj, _
           IIf(reusit, vbInformation, vbExclamation), "Robot SAP - teste"
End Sub
