Attribute VB_Name = "Browser"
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
'  Browser - legatura cu Edge prin msedgedriver.exe (protocolul WebDriver,
'  HTTP local, fara nimic instalat in plus). Doar Windows.
'
'  Edge-ul robotului: un profil separat (Config EdgeProfil), pornit cu
'  port de depanare (EdgePort). Pe profilul tau obisnuit Edge refuza
'  portul; in profilul robotului logarea SSO se face singura.
'  Driverul (EdgeDriverCale, DriverPort) se leaga de el prin
'  debuggerAddress. Treaba cu ServiceNow o face modulul Tichete, prin
'  RuleazaScript (JavaScript in pagina logata).
'
'  v3.84: driverul porneste ascuns (CreateProcess cu CREATE_NO_WINDOW):
'  fara consola si fara buton in bara de jos. Robotul il gaseste tot
'  prin portul lui (/status) si il opreste prin /shutdown (OpresteDriver:
'  la versiuni diferite si din meniul unelte).
' =====================================================================

Private Const SECUNDE_PORNIRE As Long = 30
Private Const SECUNDE_OPRIRE As Long = 5
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const STARTF_USESHOWWINDOW As Long = &H1
Private Const SW_HIDE As Long = 0

Private Type PornireProces          ' STARTUPINFOW
    cb As Long
    lpReserved As LongPtr
    lpDesktop As LongPtr
    lpTitle As LongPtr
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As LongPtr
    hStdInput As LongPtr
    hStdOutput As LongPtr
    hStdError As LongPtr
End Type

Private Type ProcesPornit           ' PROCESS_INFORMATION
    hProcess As LongPtr
    hThread As LongPtr
    dwProcessId As Long
    dwThreadId As Long
End Type

Private Declare PtrSafe Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, _
    ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, _
    ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, _
    ByVal lpCurrentDirectory As LongPtr, ByRef lpStartupInfo As PornireProces, _
    ByRef lpProcessInformation As ProcesPornit) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

Private mSesiune As String          ' sessionId WebDriver ("" = niciuna)
Private mDriverRefuzat As String    ' v3.84: fisierul driverului cu versiune gresita (cale|marime|data|Edge), oprit
Private mMesajRefuz As String       ' v3.84: mesajul de atunci, repetat fara sa porneasca din nou acelasi fisier

' ---------------------------------------------------------------------
'  Edge-ul robotului + driverul + sesiunea; deschide pagina de tichete si
'  asteapta logarea (window.g_ck). Se poate apela de mai multe ori.
' ---------------------------------------------------------------------
Public Sub Porneste()
    Dim baza As String, json As String, versEdge As String, versDriver As String, refuz As String
    Dim status As Long
    Dim pornit As Boolean, oprit As Boolean

    baza = AdresaServiceNow()

    ' 1. Edge-ul robotului, cu port de depanare
    json = Http("GET", "http://localhost:" & PortEdge() & "/json/version", "", 3, status)
    If status <> 200 Then
        PornesteEdge PaginaStart()
        json = AsteaptaRaspuns("http://localhost:" & PortEdge() & "/json/version", "Edge-ul robotului (portul " & PortEdge() & ")")
    End If
    versEdge = BrowserLogica.JsonValoare(json, "Browser")

    ' 2. Driverul (v3.84: pornit ascuns). Un fisier cu versiune gresita, deja oprit, nu se mai porneste pana nu
    '    il inlocuiesti (altfel SENTRY l-ar porni la fiecare minut si fisierul ar ramane blocat).
    refuz = SemnaturaDriver() & "|" & BrowserLogica.VersiuneMajora(versEdge)
    json = Http("GET", "http://localhost:" & PortDriver() & "/status", "", 3, status)
    If status <> 200 Then
        If Len(mDriverRefuzat) > 0 And mDriverRefuzat = refuz Then Err.Raise ERR_CONFIG, "Browser", mMesajRefuz
        PornesteDriver
        pornit = True
        json = AsteaptaRaspuns("http://localhost:" & PortDriver() & "/status", "msedgedriver (portul " & PortDriver() & ")")
    End If
    versDriver = BrowserLogica.JsonValoare(json, "version")
    If Not BrowserLogica.VersiuniPotrivite(versEdge, versDriver) Then
        oprit = OpresteDriver()
        mMesajRefuz = BrowserLogica.MesajVersiuniDiferite(versEdge, versDriver, CaleDriver(), oprit)
        mDriverRefuzat = ""
        If pornit And oprit Then mDriverRefuzat = refuz
        Err.Raise ERR_CONFIG, "Browser", mMesajRefuz
    End If
    mDriverRefuzat = ""

    ' 3. Sesiunea WebDriver, legata de Edge-ul deja pornit
    If Len(mSesiune) > 0 Then
        Http "GET", UrlSesiune("/url"), "", 5, status
        If status <> 200 Then mSesiune = ""
    End If
    If Len(mSesiune) = 0 Then
        json = Http("POST", "http://localhost:" & PortDriver() & "/session", _
                    "{""capabilities"":{""alwaysMatch"":{""ms:edgeOptions"":{""debuggerAddress"":""localhost:" & PortEdge() & """}}}}", _
                    30, status)
        mSesiune = BrowserLogica.JsonValoare(json, "sessionId")
        If Len(mSesiune) = 0 Then
            Err.Raise ERR_CONFIG, "Browser", "msedgedriver nu s-a putut lega de Edge-ul robotului: " & MesajEroare(json, status)
        End If
        Jurnal.Scrie "Tichet", "sesiune WebDriver pornita (Edge " & BrowserLogica.VersiuneMajora(versEdge) & ")"
    End If

    ' 4. Pagina de tichete, logata (pe tabul cu ServiceNow: Edge poate inchide tabul de pornire)
    AlegeFereastra baza
    If InStr(1, UrlCurent(), baza, vbTextCompare) <> 1 Then Deschide PaginaStart()
    AsteaptaLogarea
End Sub

' Deschide o adresa in Edge-ul robotului.
Public Sub Deschide(ByVal url As String)
    Dim json As String
    Dim status As Long

    VerificaSesiunea
    json = Http("POST", UrlSesiune("/url"), "{""url"":" & BrowserLogica.JsonText(url) & "}", 60, status)
    If status <> 200 Then Err.Raise ERR_CONFIG, "Browser", "Edge nu a deschis pagina: " & MesajEroare(json, status)
End Sub

' JavaScript in pagina deschisa (WebDriver execute/async). Scriptul intoarce
' rezultatul prin ultimul argument; aici vine ca text.
Public Function RuleazaScript(ByVal js As String, Optional ByVal timeoutSec As Double = 60) As String
    Dim json As String
    Dim status As Long

    VerificaSesiunea
    Http "POST", UrlSesiune("/timeouts"), "{""script"":" & CLng(timeoutSec * 1000) & "}", 10, status
    json = Http("POST", UrlSesiune("/execute/async"), "{""script"":" & BrowserLogica.JsonText(js) & ",""args"":[]}", _
                CLng(timeoutSec) + 15, status)
    If FereastraInchisa(json, status) Then
        AlegeFereastra AdresaServiceNow()
        Http "POST", UrlSesiune("/timeouts"), "{""script"":" & CLng(timeoutSec * 1000) & "}", 10, status
        json = Http("POST", UrlSesiune("/execute/async"), "{""script"":" & BrowserLogica.JsonText(js) & ",""args"":[]}", _
                    CLng(timeoutSec) + 15, status)
    End If
    If status <> 200 Then Err.Raise ERR_CONFIG, "Browser", "Scriptul din pagina nu a mers: " & MesajEroare(json, status)
    RuleazaScript = BrowserLogica.JsonValoare(json, "value")
End Function

' Adresa ServiceNow din Config (fara / la sfarsit).
Public Function Adresa() As String
    Adresa = AdresaServiceNow()
End Function

' Uita sesiunea (Edge si driverul raman deschise; Edge-ul il vezi in continuare).
Public Sub Inchide()
    mSesiune = ""
End Sub

' v3.84: opreste msedgedriver (ruleaza ascuns, deci nu mai are fereastra de inchis) prin /shutdown. Edge-ul
' robotului ramane deschis. True cand portul driverului nu mai raspunde (si cand driverul nu rula).
Public Function OpresteDriver() As Boolean
    Dim t0 As Double
    Dim status As Long

    mSesiune = ""
    Http "GET", "http://localhost:" & PortDriver() & "/status", "", 3, status
    If status <> 200 Then
        OpresteDriver = True
        Exit Function
    End If
    Http "GET", "http://localhost:" & PortDriver() & "/shutdown", "", 5, status
    t0 = Cronometru()
    Do
        Http "GET", "http://localhost:" & PortDriver() & "/status", "", 2, status
        If status <> 200 Then
            Jurnal.Scrie "Tichet", "am oprit msedgedriver (portul " & PortDriver() & ")"
            OpresteDriver = True
            Exit Function
        End If
        DoEvents
        Sleep 300
    Loop While Cronometru() - t0 < SECUNDE_OPRIRE
    Jurnal.Scrie "Tichet", "msedgedriver nu s-a oprit in " & SECUNDE_OPRIRE & " s (portul " & PortDriver() & ")"
End Function

' v3.84: meniul unelte (Panou) > Opreste msedgedriver. Nu in timpul unei rulari.
Public Sub OpresteDriverDinMeniu()
    On Error GoTo Esec
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza: opreste-l intai, apoi opreste msedgedriver.", vbExclamation, "Robot SAP - tichete"
        Exit Sub
    End If
    If OpresteDriver() Then
        MsgBox "msedgedriver e oprit. Robotul il porneste din nou, ascuns, la urmatorul tichet.", vbInformation, _
               "Robot SAP - tichete"
    Else
        MsgBox "msedgedriver nu s-a oprit. Opreste-l din Task Manager (msedgedriver.exe).", vbExclamation, _
               "Robot SAP - tichete"
    End If
    Exit Sub
Esec:
    MsgBox "Nu am putut opri msedgedriver:" & vbCrLf & Err.Description, vbExclamation, "Robot SAP - tichete"
End Sub

' Meniul Teste (Panou): legatura cu Edge, fara nicio modificare in ServiceNow.
Public Sub TestLegatura()
    On Error GoTo Esec
    Porneste
    MsgBox "Legatura cu Edge-ul robotului merge." & vbCrLf & "Pagina: " & UrlCurent(), vbInformation, "Robot SAP - tichete"
    Exit Sub
Esec:
    MsgBox "Legatura cu Edge nu merge:" & vbCrLf & Err.Description, vbExclamation, "Robot SAP - tichete"
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Function AdresaServiceNow() As String
    Dim s As String

    s = Trim$(Setari.CfgOptional("ServiceNowUrl", ""))
    If Len(s) = 0 Then
        Err.Raise ERR_CONFIG, "Browser", "Completeaza in Config (sectiunea TICHETE) ServiceNowUrl = link-ul listei tale de tichete din ServiceNow " & _
                  "(sau doar adresa serverului)."
    End If
    AdresaServiceNow = BrowserLogica.AdresaBaza(s)
End Function

' Pagina deschisa in Edge: link-ul listei din ServiceNowUrl, sau pagina Workspace daca e doar serverul.
Private Function PaginaStart() As String
    PaginaStart = BrowserLogica.PaginaTichete(Setari.CfgOptional("ServiceNowUrl", ""))
End Function

Private Function PortEdge() As Long
    PortEdge = CLng(Val(Setari.CfgOptional("EdgePort", "9222")))
End Function

Private Function PortDriver() As Long
    PortDriver = CLng(Val(Setari.CfgOptional("DriverPort", "9515")))
End Function

Private Function CaleDriver() As String
    CaleDriver = Trim$(Setari.CfgOptional("EdgeDriverCale", "C:\WebDriver\msedgedriver.exe"))
End Function

Private Function DosarProfil() As String
    Dim s As String

    s = Trim$(Setari.CfgOptional("EdgeProfil", "%LOCALAPPDATA%\RobotSAP\EdgeProfil"))
    DosarProfil = Replace(s, "%LOCALAPPDATA%", Environ$("LOCALAPPDATA"), , , vbTextCompare)
End Function

Private Sub PornesteEdge(ByVal url As String)
    Dim edge As Variant, gasit As String

    For Each edge In Array(Environ$("ProgramFiles(x86)") & "\Microsoft\Edge\Application\msedge.exe", _
                           Environ$("ProgramFiles") & "\Microsoft\Edge\Application\msedge.exe")
        If Len(Dir$(CStr(edge))) > 0 Then
            gasit = CStr(edge)
            Exit For
        End If
    Next edge
    If Len(gasit) = 0 Then Err.Raise ERR_CONFIG, "Browser", "Nu gasesc msedge.exe in Program Files."
    Shell """" & gasit & """ --remote-debugging-port=" & PortEdge() & " --user-data-dir=""" & DosarProfil() & """ """ & url & """", _
          vbNormalFocus
    Jurnal.Scrie "Tichet", "pornesc Edge-ul robotului (profilul " & DosarProfil() & ")"
End Sub

' v3.84: ascuns, fara consola si fara buton in bara de jos. CREATE_NO_WINDOW nu creeaza deloc fereastra de consola
' (nici in Windows Terminal); daca CreateProcess nu merge, Shell cu vbHide.
Private Sub PornesteDriver()
    Dim cmd As String
    Dim pornire As PornireProces
    Dim proces As ProcesPornit
    Dim cod As Long

    If Len(Dir$(CaleDriver())) = 0 Then
        Err.Raise ERR_CONFIG, "Browser", "Nu gasesc msedgedriver.exe la " & CaleDriver() & " (Config: EdgeDriverCale)."
    End If
    cmd = BrowserLogica.ComandaDriver(CaleDriver(), PortDriver())
    pornire.cb = LenB(pornire)
    pornire.dwFlags = STARTF_USESHOWWINDOW
    pornire.wShowWindow = SW_HIDE
    If CreateProcessW(0, StrPtr(cmd), 0, 0, 0, CREATE_NO_WINDOW, 0, 0, pornire, proces) <> 0 Then
        CloseHandle proces.hThread
        CloseHandle proces.hProcess
        Jurnal.Scrie "Tichet", "pornesc msedgedriver ascuns (" & CaleDriver() & ")"
    Else
        cod = Err.LastDllError
        Shell cmd, vbHide
        Jurnal.Scrie "Tichet", "pornesc msedgedriver ascuns cu Shell (CreateProcess: cod " & cod & ") (" & CaleDriver() & ")"
    End If
End Sub

' v3.84: semnatura fisierului driverului (cale, marime, data): se schimba cand il inlocuiesti.
Private Function SemnaturaDriver() As String
    Dim cale As String

    cale = CaleDriver()
    On Error Resume Next
    SemnaturaDriver = cale & "|" & CStr(FileLen(cale)) & "|" & Format$(FileDateTime(cale), "yyyymmddhhnnss")
End Function

' Asteapta pana raspunde adresa (200); intoarce raspunsul.
Private Function AsteaptaRaspuns(ByVal url As String, ByVal ce As String) As String
    Dim t0 As Double
    Dim status As Long
    Dim json As String

    t0 = Cronometru()             ' v3.79 (N1): fara salt la miezul noptii
    Do
        json = Http("GET", url, "", 3, status)
        If status = 200 Then
            AsteaptaRaspuns = json
            Exit Function
        End If
        Tastatura.VerificaOprire
        DoEvents
        Sleep 300
        If Cronometru() - t0 > SECUNDE_PORNIRE Then
            Err.Raise ERR_TIMEOUT, "Browser", ce & " nu raspunde dupa " & SECUNDE_PORNIRE & " s. Daca Edge era deja deschis " & _
                      "cu profilul robotului fara port, inchide-l si porneste din nou."
        End If
    Loop
End Function

' Pagina e logata cand are codul de siguranta g_ck (SSO-ul se face singur).
Private Sub AsteaptaLogarea()
    Dim t0 As Double
    Dim json As String, stare As String, tabel As String
    Dim status As Long

    tabel = Trim$(Setari.CfgOptional("TichetTabel", "x_demo_case"))
    t0 = Cronometru()             ' v3.79 (N1): fara salt la miezul noptii
    Do
        Http "POST", UrlSesiune("/timeouts"), "{""script"":15000}", 10, status
        json = Http("POST", UrlSesiune("/execute/async"), _
                    "{""script"":" & BrowserLogica.JsonText(BrowserLogica.ScriptStareLogare(tabel)) & ",""args"":[]}", 25, status)
        If status = 200 Then
            stare = BrowserLogica.JsonValoare(json, "value")
            If Left$(stare, 3) = "DA|" Then Exit Sub
        Else
            stare = MesajEroare(json, status)
            If FereastraInchisa(json, status) Then AlegeFereastra AdresaServiceNow()
        End If
        Tastatura.VerificaOprire
        DoEvents
        Sleep 500
        If Cronometru() - t0 > SECUNDE_PORNIRE Then
            Jurnal.Scrie "Tichet", "verificarea logarii: " & stare
            Err.Raise ERR_TIMEOUT, "Browser", "Pagina ServiceNow din Edge-ul robotului nu pare logata dupa " & SECUNDE_PORNIRE & _
                      " s. Uita-te in Edge-ul robotului: daca cere logare, logheaza-te o data acolo si porneste din nou." & _
                      vbCrLf & vbCrLf & "Ce vede robotul (trimite-mi randul acesta): " & stare
        End If
    Loop
End Sub

' Edge poate inchide tabul de la pornire (de ex. cand se face logarea SSO): sesiunea trece pe tabul
' care are deschis ServiceNow; daca niciunul nu-l are, ramane pe ultimul tab care raspunde.
Private Sub AlegeFereastra(ByVal baza As String)
    Dim json As String
    Dim h As Variant
    Dim status As Long

    json = Http("GET", UrlSesiune("/window/handles"), "", 10, status)
    If status <> 200 Then Exit Sub
    For Each h In BrowserLogica.JsonLista(json, "value")
        Http "POST", UrlSesiune("/window"), "{""handle"":" & BrowserLogica.JsonText(CStr(h)) & "}", 10, status
        If status = 200 Then
            If InStr(1, UrlCurent(), baza, vbTextCompare) = 1 Then
                Jurnal.Scrie "Tichet", "tabul cu ServiceNow: " & CStr(h)
                Exit Sub
            End If
        End If
    Next h
End Sub

' Raspunsul WebDriver spune ca tabul sesiunii s-a inchis ("no such window")?
Private Function FereastraInchisa(ByVal json As String, ByVal status As Long) As Boolean
    FereastraInchisa = (status = 404 And InStr(1, json, "no such window", vbTextCompare) > 0)
End Function

Private Function UrlCurent() As String
    Dim json As String
    Dim status As Long

    json = Http("GET", UrlSesiune("/url"), "", 10, status)
    If status = 200 Then UrlCurent = BrowserLogica.JsonValoare(json, "value")
End Function

Private Sub VerificaSesiunea()
    If Len(mSesiune) = 0 Then Err.Raise ERR_CONFIG, "Browser", "Nu e pornita legatura cu Edge (Browser.Porneste)."
End Sub

Private Function UrlSesiune(ByVal cale As String) As String
    UrlSesiune = "http://localhost:" & PortDriver() & "/session/" & mSesiune & cale
End Function

Private Function MesajEroare(ByVal json As String, ByVal status As Long) As String
    Dim m As String

    m = BrowserLogica.JsonValoare(json, "message")
    If Len(m) = 0 Then m = Left$(json, 200)
    If status = 0 Then m = "fara raspuns de la msedgedriver"
    MesajEroare = m & " (HTTP " & status & ")"
End Function

' HTTP local catre Edge / driver. status = 0 cand nu raspunde nimeni.
Private Function Http(ByVal metoda As String, ByVal url As String, ByVal corp As String, _
                      ByVal timeoutSec As Long, ByRef status As Long) As String
    Dim h As Object

    status = 0
    On Error GoTo Gata
    Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    h.SetTimeouts 2000, 2000, 10000, timeoutSec * 1000
    h.Open metoda, url, False
    If Len(corp) > 0 Then
        h.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
        h.Send corp
    Else
        h.Send
    End If
    status = h.Status
    Http = h.ResponseText
Gata:
End Function
