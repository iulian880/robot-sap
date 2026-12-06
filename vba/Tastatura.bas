Attribute VB_Name = "Tastatura"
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
'  Tastatura - trimite taste catre fereastra din prim-plan.
'
'  Regula de siguranta: fiecare tasta se trimite DOAR daca fereastra
'  din prim-plan este exact cea asteptata (hAsteptat). Altfel robotul
'  se opreste cu eroare si nu mai trimite nimic.
'
'  Secventa de taste = elemente despartite prin spatiu:
'      ENTER   TAB*3   CTRL+S   SHIFT+TAB   F8   CTRL+SHIFT+F1
'  Taste cunoscute: ENTER TAB ESC SPACE BACKSPACE DELETE INSERT HOME END
'      PGUP PGDN UP DOWN LEFT RIGHT F1..F24, litere A-Z, cifre 0-9
'      si tasta /  (de ex. CTRL+/ = caseta de comanda din SAP)
'  Modificatori: CTRL SHIFT ALT
'  URMATORUL = du cursorul in campul urmator dupa o valoare care a umplut
'      campul: SAP sare singur (Automatic TAB), deci de obicei nu apasa
'      nimic; apasa TAB doar cand SAP n-a sarit (lista de istoric deschisa)
'      sau cand Config SapSaltAutomat = NU.
'  Lista de istoric a SAP peste ecran conteaza ca ecranul (SapNavigare.InFata).
'  v3.98 (RitmSap): dupa fiecare tasta care lucreaza doar in ecran (TAB,
'      CTRL+TAB, URMATORUL, textul tastat) robotul asteapta ca SAP sa o fi
'      terminat (SapRitm), nu o pauza fixa: repede cand SAP e repede, cat
'      trebuie cand e lent (de ex. laptopul pe baterie). ENTER, F-urile si
'      celelalte taste care pot merge la server pastreaza PauzaTasteMs; acolo
'      asteapta pasul urmator (titlul ecranului, ASTEAPTA_SCHIMBARE).
' =====================================================================

Private Declare PtrSafe Function VkKeyScanW Lib "user32" (ByVal ch As Integer) As Integer

Private Const VK_SHIFT As Long = 16
Private Const VK_CONTROL As Long = 17
Private Const VK_MENU As Long = 18
Private Const VK_PAUSE As Long = 19
Private Const VK_LWIN As Long = 91
Private Const VK_RWIN As Long = 92

Private Const KEYEVENTF_EXTENDEDKEY As Long = 1
Private Const KEYEVENTF_KEYUP As Long = 2

Private mOprireCeruta As Boolean    ' pus pe True de butonul OPRESTE din Panou
Private mBlocat As Double           ' cat a tinut Windows apasarile de taste in pasul curent (s)
Private mUrmatorul As String        ' ce a facut ultima tasta URMATORUL (pentru Log)
Private mUltimeleLocale As Boolean  ' v3.98: ultimele taste trimise au lucrat doar in ecran (fara server)

Private Const TASTA_URMATORUL As String = "URMATORUL"
Private Const ASTEAPTA_LISTA_MS As Long = 400     ' cat las listei de istoric sa apara, la URMATORUL
Private Const SECUNDE_REVENIRE As Double = 2       ' nicio fereastra in fata: cat astept sa revina SAP

' Tastarea textului litera cu litera (Unicode), fara clipboard: SendInput cu
' KEYEVENTF_UNICODE. Structura INPUT se construieste octet cu octet, ca sa
' mearga la fel pe Office pe 64 si pe 32 de biti.
Private Declare PtrSafe Function SendInput Lib "user32" (ByVal nInputs As Long, ByVal pInputs As LongPtr, ByVal cbSize As Long) As Long
Private Const INPUT_KEYBOARD As Long = 1
Private Const KEYEVENTF_UNICODE As Long = 4
Private Const LITERE_PE_RAFALA As Long = 8     ' dupa atatea litere, o pauza de 1 ms

' Butonul OPRESTE: robotul se opreste la urmatoarea verificare.
Public Sub CereOprire()
    mOprireCeruta = True
End Sub

Public Sub ResetOprire()
    mOprireCeruta = False
End Sub

' ---------------------------------------------------------------------
'  Trimite o secventa de taste ferestrei hAsteptat.
' ---------------------------------------------------------------------
Public Sub ApasaTaste(ByVal secventa As String, ByVal hAsteptat As LongPtr)
    Dim elemente() As String
    Dim e As String
    Dim i As Long, k As Long
    Dim repet As Long
    Dim pos As Long
    Dim pauza As Long
    Dim ultimEl As Long
    Dim tPompa As Double
    Dim ritm As Boolean

    If hAsteptat = 0 Then
        Err.Raise ERR_FEREASTRA, "Tastatura", "Nu am o fereastra tinta pentru taste."
    End If

    pauza = Setari.CfgNum("PauzaTasteMs")
    secventa = Trim$(secventa)
    If Len(secventa) = 0 Then Exit Sub

    ' Intai validez toata secventa, ca sa nu ma opresc la jumatate
    ' din cauza unei greseli de scriere.
    elemente = Split(secventa, " ")
    ultimEl = -1
    For i = LBound(elemente) To UBound(elemente)
        e = Trim$(elemente(i))
        If Len(e) > 0 Then
            DesparteRepetare e, repet
            ValideazaCombinatie e
            ultimEl = i
        End If
    Next i

    tPompa = Cronometru()
    mBlocat = 0
    For i = LBound(elemente) To UBound(elemente)
        e = Trim$(elemente(i))
        If Len(e) > 0 Then
            DesparteRepetare e, repet
            For k = 1 To repet
                VerificaOprire
                If Not SapNavigare.InFata(hAsteptat) Then
                    ' o clipa fara nicio fereastra in fata (SAP isi reface ecranul): astept sa revina
                    If Not SapNavigare.RevineInFata(hAsteptat, SECUNDE_REVENIRE) Then Err.Raise ERR_FEREASTRA, "Tastatura", _
                        "Fereastra din prim-plan s-a schimbat inainte de tasta " & e & _
                        ". Acum este: " & DescrieFereastra(GetForegroundWindow())
                End If
                ' ASTEAPTA_SCHIMBARE urmeaza: copia ecranului se face chiar inainte de
                ' ultima tasta (de obicei ENTER/F3), dupa TAB-urile care muta cursorul
                If i = ultimEl And k = repet Then
                    If SapNavigare.AmprentaCeruta() Then SapNavigare.RetineAmprenta hAsteptat
                End If
                ritm = SapRitm.PentruTasta(hAsteptat, e)
                If ritm Then SapRitm.InainteDeTasta hAsteptat
                If UCase$(e) = TASTA_URMATORUL Then
                    CampulUrmator hAsteptat
                    If Not ritm Then Sleep pauza
                ElseIf ritm Then
                    ApasaCombinatie e
                    SapRitm.DupaTasta hAsteptat, e
                Else
                    ' v4.03: tasta catre server (ENTER, F-uri): contoarele I/O ale SAP Logon de dinainte
                    If SapServer.PentruTasta(hAsteptat, e) Then SapServer.InainteDeTasta hAsteptat, e
                    ApasaCombinatie e
                    Sleep pauza
                End If
                ' la secvente lungi (de ex. DOWN*50), Excel se redeseneaza intre taste
                If Cronometru() - tPompa > 0.25 Then
                    PompaMesaje
                    tPompa = Cronometru()
                End If
            Next k
        End If
    Next i
    mUltimeleLocale = RitmLogica.SecventaLocala(secventa)
    ' in mod normal fiecare apasare dureaza sub o milisecunda; altfel o tine Windows
    ' (de ex. un program care urmareste tastatura): apare in Log ca LENT
    Jurnal.NotaLenta "Windows a tinut apasarile de taste (" & secventa & ")", mBlocat
End Sub

' v3.98: ultimele taste trimise au lucrat doar in ecran (TAB, text...), deci SAP nu e la server.
Public Function UltimeleTasteLocale() As Boolean
    UltimeleTasteLocale = mUltimeleLocale
End Function

' La pornirea rularii: nu stiu ce s-a apasat inainte.
Public Sub UitaTaste()
    mUltimeleLocale = False
End Sub

' ---------------------------------------------------------------------
'  Tasteaza textul litera cu litera in fereastra hAsteptat, fara clipboard
'  (fiecare litera ca tasta Unicode, deci nu conteaza layoutul tastaturii).
'  Aceeasi regula ca la taste: fiecare litera pleaca doar daca fereastra
'  din prim-plan este cea asteptata. Intoarce False (si nu tasteaza nimic)
'  daca textul are Enter/Tab sau daca Windows refuza chiar prima litera;
'  atunci apelantul il lipeste prin clipboard, ca inainte.
' ---------------------------------------------------------------------
Public Function TasteazaText(ByVal text As String, ByVal hAsteptat As LongPtr) As Boolean
    Dim buf() As Byte
    Dim cb As Long, inceput As Long, i As Long, k As Long, cod As Long
    Dim p As LongPtr
    Dim tPompa As Double, tTasta As Double
    Dim trimise As Long
    Dim ritm As Boolean
    Dim fata As LongPtr, fataPrec As LongPtr

    If hAsteptat = 0 Then
        Err.Raise ERR_FEREASTRA, "Tastatura", "Nu am o fereastra tinta pentru text."
    End If
    For i = 1 To Len(text)
        cod = AscW(Mid$(text, i, 1)) And &HFFFF&
        If cod < 32 Then Exit Function          ' Enter, Tab etc.: doar prin clipboard
    Next i
    If Len(text) = 0 Then
        TasteazaText = True
        Exit Function
    End If

    ' structura INPUT: 40 de octeti pe Office 64 de biti, 28 pe 32 de biti;
    ' partea de tastatura incepe la octetul 8, respectiv 4
    cb = IIf(LenB(p) = 8, 40, 28)
    inceput = IIf(LenB(p) = 8, 8, 4)
    ReDim buf(0 To 2 * cb - 1)
    For k = 0 To 1                               ' 0 = litera apasata, 1 = litera ridicata
        buf(k * cb) = INPUT_KEYBOARD
        buf(k * cb + inceput + 4) = IIf(k = 0, KEYEVENTF_UNICODE, KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP)
    Next k
    tPompa = Cronometru()
    mBlocat = 0
    ritm = SapRitm.PentruTasta(hAsteptat, "A")
    If ritm Then SapRitm.InainteDeTasta hAsteptat
    fataPrec = GetForegroundWindow()

    For i = 1 To Len(text)
        VerificaOprire
        If Not SapNavigare.InFata(hAsteptat) Then
            If Not SapNavigare.RevineInFata(hAsteptat, SECUNDE_REVENIRE) Then Err.Raise ERR_FEREASTRA, "Tastatura", _
                "Fereastra din prim-plan s-a schimbat in timpul textului (la litera " & i & " din " & Len(text) & _
                "). Acum este: " & DescrieFereastra(GetForegroundWindow())
        End If
        ' v3.98: lista de istoric s-a deschis (sau inchis) in timpul textului: literele urmatoare
        ' pleaca abia dupa ce SAP a terminat schimbarea, ca sa nu se piarda intre ferestre
        If ritm Then
            fata = GetForegroundWindow()
            If fata <> fataPrec Then
                SapRitm.AsteaptaGata hAsteptat
                fataPrec = GetForegroundWindow()
            End If
        End If
        ' ASTEAPTA_SCHIMBARE urmeaza: copia ecranului chiar inainte de ultima litera
        If i = Len(text) Then
            If SapNavigare.AmprentaCeruta() Then SapNavigare.RetineAmprenta hAsteptat
        End If
        cod = AscW(Mid$(text, i, 1)) And &HFFFF&
        For k = 0 To 1
            buf(k * cb + inceput + 2) = cod And &HFF
            buf(k * cb + inceput + 3) = (cod \ 256) And &HFF
        Next k
        tTasta = Cronometru()
        trimise = SendInput(2, VarPtr(buf(0)), cb)
        tTasta = Cronometru() - tTasta
        If tTasta >= 0.05 Then mBlocat = mBlocat + tTasta
        If trimise <> 2 Then
            If i = 1 Then Exit Function          ' nu s-a tastat nimic: apelantul foloseste clipboardul
            Err.Raise ERR_TASTE, "Tastatura", "Windows a refuzat tastarea textului la litera " & i & " din " & Len(text) & "."
        End If
        ' cate o pauza scurta la cateva litere, ca SAP sa tina pasul
        If i Mod LITERE_PE_RAFALA = 0 Then Sleep 1
        If Cronometru() - tPompa > 0.25 Then
            PompaMesaje
            tPompa = Cronometru()
        End If
    Next i

    Jurnal.NotaLenta "Windows a tinut tastarea textului (" & Len(text) & " litere)", mBlocat
    ' v3.98: pasul urmator pleaca dupa ce SAP a scris toate literele in camp
    If ritm Then SapRitm.DupaTasta hAsteptat, "text"
    mUltimeleLocale = True
    TasteazaText = True
End Function

' ---------------------------------------------------------------------
'  URMATORUL: cursorul trebuie sa ajunga in campul urmator, dupa o valoare
'  care a umplut campul. SAP sare singur (Automatic TAB in optiunile SAP
'  GUI), dar nu si cand lista de istoric e deschisa peste camp: atunci
'  apas TAB (o inchide si trece la campul urmator, ca de mana).
'  Config SapSaltAutomat = NU (saltul automat oprit in SAP GUI): TAB mereu.
' ---------------------------------------------------------------------
Private Sub CampulUrmator(ByVal h As LongPtr)
    Dim t0 As Double
    Dim ritm As Boolean

    ritm = SapRitm.PentruTasta(h, TASTA_URMATORUL)
    If Not Setari.CfgBoolOptional("SapSaltAutomat", True) Then
        ApasaCombinatie "TAB"
        If ritm Then SapRitm.DupaTasta h, "TAB"
        mUrmatorul = "TAB (SapSaltAutomat = NU)"
        Exit Sub
    End If
    ' v3.98: intai SAP termina literele de dinainte (pe baterie poate dura); abia apoi caut lista
    If ritm Then SapRitm.AsteaptaGata h
    ' lista apare la cateva zeci de ms dupa litera: ii las timp
    t0 = Cronometru()
    Do
        If SapNavigare.EsteListaIstoric(GetForegroundWindow()) Then
            If ritm Then SapRitm.InainteDeTasta h
            ApasaCombinatie "TAB"
            If ritm Then SapRitm.DupaTasta h, "TAB"
            mUrmatorul = "TAB (lista de istoric era deschisa, SAP nu sarise singur)"
            Exit Sub
        End If
        If (Cronometru() - t0) * 1000# >= ASTEAPTA_LISTA_MS Then Exit Do
        PompaMesaje
        Sleep 20
    Loop
    mUrmatorul = "nimic (SAP a sarit singur in campul urmator)"
End Sub

' Ce a facut ultima tasta URMATORUL (si o uita).
Public Function DescriereUrmatorul() As String
    DescriereUrmatorul = mUrmatorul
    mUrmatorul = ""
End Function

' ---------------------------------------------------------------------
'  Oprire de urgenta. Se apeleaza inainte de fiecare tasta si in
'  fiecare bucla de asteptare.
'    - tasta Pause apasata, sau
'    - mouse-ul dus in coltul din stanga-sus al ecranului principal
' ---------------------------------------------------------------------
Public Sub VerificaOprire()
    Dim pt As POINTAPI

    If mOprireCeruta Then
        mOprireCeruta = False
        Err.Raise ERR_OPRIRE, "Tastatura", "Oprit de utilizator (butonul OPRESTE din Panou)."
    End If

    If (GetAsyncKeyState(VK_PAUSE) And &H8000) <> 0 Then
        Err.Raise ERR_OPRIRE, "Tastatura", "Oprit de utilizator (tasta Pause)."
    End If

    If GetCursorPos(pt) <> 0 Then
        If pt.x >= 0 And pt.x <= 2 And pt.y >= 0 And pt.y <= 2 Then
            Err.Raise ERR_OPRIRE, "Tastatura", "Oprit de utilizator (mouse in coltul stanga-sus)."
        End If
    End If
End Sub

' ---------------------------------------------------------------------
'  Asteapta ca utilizatorul sa ia mana de pe Ctrl / Shift / Alt / Win.
'  Altfel un ENTER al robotului ar deveni, de exemplu, CTRL+ENTER.
' ---------------------------------------------------------------------
Public Sub AsteaptaModificatoriLiberi(Optional ByVal timeoutSec As Double = 5)
    Dim t0 As Double

    t0 = Cronometru()
    Do While ModificatorApasat()
        If Cronometru() - t0 > timeoutSec Then
            Err.Raise ERR_TASTE, "Tastatura", "Ctrl, Shift, Alt sau tasta Windows este tinuta apasata."
        End If
        PompaMesaje
        Sleep 50
    Loop
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Function ModificatorApasat() As Boolean
    ModificatorApasat = _
        (GetAsyncKeyState(VK_SHIFT) And &H8000) <> 0 Or _
        (GetAsyncKeyState(VK_CONTROL) And &H8000) <> 0 Or _
        (GetAsyncKeyState(VK_MENU) And &H8000) <> 0 Or _
        (GetAsyncKeyState(VK_LWIN) And &H8000) <> 0 Or _
        (GetAsyncKeyState(VK_RWIN) And &H8000) <> 0
End Function

' "TAB*3" -> element = "TAB", repet = 3
Private Sub DesparteRepetare(ByRef element As String, ByRef repet As Long)
    Dim pos As Long
    Dim s As String

    repet = 1
    pos = InStr(element, "*")
    If pos > 0 Then
        s = Mid$(element, pos + 1)
        element = Left$(element, pos - 1)
        If Not IsNumeric(s) Then
            Err.Raise ERR_TASTE, "Tastatura", "Repetare invalida: *" & s
        End If
        repet = CLng(s)
        If repet < 1 Or repet > 200 Then
            Err.Raise ERR_TASTE, "Tastatura", "Repetare in afara limitelor (1-200): *" & s
        End If
    End If
End Sub

Private Sub ValideazaCombinatie(ByVal element As String)
    Dim parti() As String
    Dim i As Long
    Dim ext As Boolean
    Dim vk As Long

    If UCase$(element) = TASTA_URMATORUL Then Exit Sub
    parti = Split(UCase$(ExpandeazaSlash(element)), "+")
    For i = LBound(parti) To UBound(parti)
        vk = CodTasta(parti(i), ext)
    Next i
End Sub

Private Sub ApasaCombinatie(ByVal element As String)
    Dim parti() As String
    Dim vk() As Long
    Dim ext() As Boolean
    Dim i As Long, n As Long

    parti = Split(UCase$(ExpandeazaSlash(element)), "+")
    n = UBound(parti)
    ReDim vk(0 To n)
    ReDim ext(0 To n)

    For i = 0 To n
        vk(i) = CodTasta(parti(i), ext(i))
    Next i

    ' modificatorii jos, tasta jos si sus, modificatorii sus (in ordine inversa)
    For i = 0 To n - 1
        TastaJos vk(i), ext(i)
        Sleep 15
    Next i

    TastaJos vk(n), ext(n)
    Sleep 15
    TastaSus vk(n), ext(n)

    For i = n - 1 To 0 Step -1
        Sleep 15
        TastaSus vk(i), ext(i)
    Next i
End Sub

Private Sub TastaJos(ByVal vk As Long, ByVal ext As Boolean)
    Dim f As Long
    If ext Then f = KEYEVENTF_EXTENDEDKEY
    Trimite vk, f
End Sub

Private Sub TastaSus(ByVal vk As Long, ByVal ext As Boolean)
    Dim f As Long
    f = KEYEVENTF_KEYUP
    If ext Then f = f Or KEYEVENTF_EXTENDEDKEY
    Trimite vk, f
End Sub

' Trimite o apasare (jos sau sus) si cronometreaza cat a tinut-o Windows.
Private Sub Trimite(ByVal vk As Long, ByVal f As Long)
    Dim t As Double

    t = Cronometru()
    keybd_event CByte(vk), CByte(MapVirtualKeyW(vk, 0) And &HFF), f, 0
    t = Cronometru() - t
    If t >= 0.05 Then mBlocat = mBlocat + t
End Sub

' Numele tastei -> cod virtual. "extins" = tasta din blocul de navigare.
Private Function CodTasta(ByVal nume As String, ByRef extins As Boolean) As Long
    Dim n As Long

    extins = False
    nume = UCase$(Trim$(nume))

    Select Case nume
        Case "ENTER":     CodTasta = 13
        Case "TAB":       CodTasta = 9
        Case "ESC":       CodTasta = 27
        Case "SPACE":     CodTasta = 32
        Case "BACKSPACE": CodTasta = 8
        Case "CTRL":      CodTasta = VK_CONTROL
        Case "SHIFT":     CodTasta = VK_SHIFT
        Case "ALT":       CodTasta = VK_MENU
        Case "PGUP":      CodTasta = 33: extins = True
        Case "PGDN":      CodTasta = 34: extins = True
        Case "END":       CodTasta = 35: extins = True
        Case "HOME":      CodTasta = 36: extins = True
        Case "LEFT":      CodTasta = 37: extins = True
        Case "UP":        CodTasta = 38: extins = True
        Case "RIGHT":     CodTasta = 39: extins = True
        Case "DOWN":      CodTasta = 40: extins = True
        Case "INSERT":    CodTasta = 45: extins = True
        Case "DELETE":    CodTasta = 46: extins = True
    End Select
    If CodTasta <> 0 Then Exit Function

    ' F1 .. F24
    If Len(nume) >= 2 And Left$(nume, 1) = "F" Then
        If IsNumeric(Mid$(nume, 2)) Then
            n = CLng(Mid$(nume, 2))
            If n >= 1 And n <= 24 Then
                CodTasta = 111 + n
                Exit Function
            End If
        End If
    End If

    ' cod virtual direct, de forma #191 (folosit intern pentru tasta /)
    If Len(nume) >= 2 And Left$(nume, 1) = "#" Then
        If IsNumeric(Mid$(nume, 2)) Then
            CodTasta = CLng(Mid$(nume, 2))
            Exit Function
        End If
    End If

    ' o litera sau o cifra
    If Len(nume) = 1 Then
        If (nume >= "A" And nume <= "Z") Or (nume >= "0" And nume <= "9") Then
            CodTasta = Asc(nume)
            Exit Function
        End If
    End If

    Err.Raise ERR_TASTE, "Tastatura", "Tasta necunoscuta: '" & nume & "'"
End Function

' Tasta / depinde de layoutul tastaturii: Windows spune ce tasta fizica
' o produce si daca are nevoie de Shift. "CTRL+/" devine "CTRL+#191"
' sau, pe layouturile unde / este pe Shift, "CTRL+SHIFT+#55".
Private Function ExpandeazaSlash(ByVal element As String) As String
    Dim scan As Integer
    Dim vk As Long

    If InStr(element, "/") = 0 Then
        ExpandeazaSlash = element
        Exit Function
    End If

    scan = VkKeyScanW(47)
    If scan = -1 Then
        Err.Raise ERR_TASTE, "Tastatura", "Layoutul curent de tastatura nu are tasta /."
    End If

    vk = scan And &HFF
    If (scan And &H100) <> 0 Then
        ExpandeazaSlash = Replace(element, "/", "SHIFT+#" & vk)
    Else
        ExpandeazaSlash = Replace(element, "/", "#" & vk)
    End If
End Function
