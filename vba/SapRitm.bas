Attribute VB_Name = "SapRitm"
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
'  SapRitm (v3.98) - robotul tine ritmul SAP-ului, nu al ceasului.
'
'  Dupa fiecare tasta care lucreaza doar in ecran (TAB, CTRL+TAB, textul
'  tastat; vezi RitmLogica.TastaLocala) robotul asteapta ca SAP sa o fi
'  terminat, inainte de urmatoarea:
'    - firul SAP care primeste tastele a lucrat dupa tasta (ciclurile de
'      procesor ale firului cresc: QueryThreadCycleTime) si apoi a stat
'      linistit LinisteTastaMs;
'    - fereastra din fata nu s-a mai schimbat 30 ms (lista de istoric a SAP
'      se inchide sau se deschide abia dupa tasta);
'    - SAP raspunde imediat la un mesaj gol (WM_NULL): e inapoi in bucla lui.
'  Pe un laptop rapid asta inseamna cateva zeci de ms pe tasta; pe baterie,
'  cat ii trebuie SAP-ului. Nimic de aici nu trimite taste.
'  Fara masurarea procesorului (Windows o refuza): ritm simplu, PauzaTasteMs
'  si asteptarea ferestrei din fata. Config RitmSap = NU: ca pana la v3.97.
' =====================================================================

Private Declare PtrSafe Function OpenThread Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
    ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
' Currency = 64 de biti, la fel pe Office 32 si 64 (valoarea bruta / 10000)
Private Declare PtrSafe Function QueryThreadCycleTime Lib "kernel32" (ByVal hThread As LongPtr, ByRef cicluri As Currency) As Long
Private Declare PtrSafe Function GetCurrentThread Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, _
    ByRef lpdwResult As LongPtr) As LongPtr

Private Const THREAD_QUERY_LIMITED_INFORMATION As Long = &H800
Private Const WM_NULL As Long = 0
Private Const SMTO_ABORTIFHUNG As Long = 2
Private Const RASPUNS_TIMEOUT_MS As Long = 250   ' cat astept raspunsul la WM_NULL
Private Const RASPUNS_LENT_MS As Double = 30     ' raspuns mai lent = SAP inca lucra
Private Const ZGOMOT_CICLURI As Double = 20000   ' sub atat (cateva microsecunde) nu conteaza ca lucru
Private Const CICLURI_MINIME_PE_MS As Double = 500000#   ' calibrare prea mica (Excel intrerupt): cel putin 0,5 GHz
Private Const CALIBRARE_MS As Double = 15
Private Const MAX_FIRE As Long = 4
Private Const LIMITE_OPRIRE As Long = 3          ' atatea limite la rand: SAP pare mereu ocupat, ritm simplu
Private Const FARA_LUCRU_OPRIRE As Long = 4      ' atatea taste la rand fara lucru vazut: masurarea nu vede SAP-ul
Private Const PRAG_LOG_MS As Double = 250        ' in Log doar pasii cu o asteptare mai lunga
Private Const STABIL_SIMPLU_MS As Double = 60     ' ritm simplu: fereastra din fata neschimbata atata
Private Const MAX_SIMPLU_MS As Double = 1500

Private mCicluriPeMs As Double      ' cicluri pe ms ale unui nucleu; 0 = necalibrat, -1 = indisponibil
' firele SAP urmarite (cel mult MAX_FIRE), cu handle-ul deschis si ultima citire; tablourile se fac la prima
' folosire (AsiguraFire): un tablou fix la nivel de modul opreste LibreOffice sa vada declaratiile de dupa el
Private mFirId() As Long
Private mFirH() As LongPtr
Private mFirCicluri() As Double
Private mFirTimp() As Double
Private mFireGata As Boolean
Private mUrmatorFir As Long

Private mPrudent As Boolean         ' dupa o reluare (VERIFICA): liniste mai lunga intre taste
Private mFaraProcesor As Boolean    ' rularea asta: ritm simplu (procesorul nu ajuta)
Private mMotivSimplu As String
Private mMotivAnuntat As Boolean     ' trecerea pe ritm simplu a fost scrisa in Log
Private mLimiteLaRand As Long
Private mFaraLucruLaRand As Long

' statistica pasului curent (pentru Log)
Private mTaste As Long
Private mMaxMs As Double
Private mTastaMax As String
Private mLimite As Long
Private mFaraLucru As Long

' ---------------------------------------------------------------------
'  Pornirea unei rulari (sau a unui tichet nou din lista).
' ---------------------------------------------------------------------
Public Sub StartRulare()
    mPrudent = False
    mFaraProcesor = False
    mMotivSimplu = ""
    mMotivAnuntat = False
    mLimiteLaRand = 0
    mFaraLucruLaRand = 0
    InchideFire
    ResetPas
End Sub

' Config RitmSap (DA implicit).
Public Function Pornit() As Boolean
    Pornit = Setari.CfgBoolOptional("RitmSap", True)
End Function

' Tasta asta, in fereastra asta, se trimite in ritmul SAP? Doar tastele locale (RitmLogica.TastaLocala),
' doar in ferestrele SAP (SapClase) si popup-urile lui (PopupClase), nu in browser.
Public Function PentruTasta(ByVal h As LongPtr, ByVal tasta As String) As Boolean
    Dim clasa As String

    If h = 0 Then Exit Function
    If Not RitmLogica.TastaLocala(tasta) Then Exit Function
    If Not Pornit() Then Exit Function
    clasa = ClasaFereastra(h)
    PentruTasta = Potriveste(clasa, Setari.CfgOptional("SapClase", "SAP_FRONTEND_SESSION"), True) Or _
                  Potriveste(clasa, Setari.CfgOptional("PopupClase", "#32770"), True)
End Function

' Ritmul dupa procesor e folosit acum?
Public Function CuProcesor() As Boolean
    If Not Pornit() Or mFaraProcesor Then Exit Function
    If mCicluriPeMs = 0 Then Calibreaza
    CuProcesor = (mCicluriPeMs > 0)
End Function

Public Sub SetPrudent(ByVal activ As Boolean)
    mPrudent = activ
End Sub

Public Function Prudent() As Boolean
    Prudent = mPrudent
End Function

' Pentru Log, la START.
Public Function DescriereStart() As String
    If Not Pornit() Then
        DescriereStart = "ritm SAP oprit (Config RitmSap = NU): PauzaTasteMs intre taste, ca pana la v3.97"
    ElseIf CuProcesor() Then
        DescriereStart = "ritm SAP: dupa fiecare TAB / text astept ca SAP sa termine (procesorul firului SAP, " & _
                         "fereastra din fata, raspunsul SAP); liniste " & LinisteMs() & " ms, cel mult " & MaxMs() & _
                         " ms pe tasta"
    Else
        DescriereStart = "ritm SAP simplu (" & IIf(Len(mMotivSimplu) > 0, mMotivSimplu, "procesorul nu se poate masura") & _
                         "): PauzaTasteMs si fereastra din fata stabila"
    End If
End Function

' ---------------------------------------------------------------------
'  Inainte de o tasta: punctul de plecare al masurarii (firul ferestrei h
'  si al ferestrei din fata, de ex. lista de istoric).
' ---------------------------------------------------------------------
Public Sub InainteDeTasta(ByVal h As LongPtr)
    Dim d As Double

    If Not CuProcesor() Then Exit Sub
    d = CicluriNoi(h, GetForegroundWindow())
End Sub

' ---------------------------------------------------------------------
'  Dupa o tasta locala (sau dupa un text tastat): asteapta ca SAP sa o
'  termine. tasta = numele ei, pentru Log.
' ---------------------------------------------------------------------
Public Sub DupaTasta(ByVal h As LongPtr, ByVal tasta As String)
    If Not Pornit() Then Exit Sub
    If CuProcesor() Then
        AsteaptaProcesor h, tasta, True
    Else
        AsteaptaSimplu h, tasta
    End If
End Sub

' Fara tasta: SAP sa fie linistit si fereastra din fata stabila (de ex. inainte de URMATORUL,
' dupa ce robotul a inchis lista de istoric).
Public Sub AsteaptaGata(ByVal h As LongPtr)
    If Not Pornit() Then Exit Sub
    If CuProcesor() Then
        InainteDeTasta h
        AsteaptaProcesor h, "", False
    Else
        AsteaptaSimplu h, ""
    End If
End Sub

' Pentru asezarea ecranului (SapNavigare): a lucrat SAP mult de la ultima intrebare?
' False si cand procesorul nu se poate masura.
Public Function Ocupat(ByVal h As LongPtr) As Boolean
    Dim d As Double, dt As Double, t As Double
    Dim i As Long

    If Not CuProcesor() Then Exit Function
    i = IndexFir(FirFereastra(h))
    If i = 0 Then Exit Function
    t = Cronometru()
    dt = (t - mFirTimp(i)) * 1000#
    d = CicluriNoi(h, 0)
    If dt > 0 And dt < 2000 Then Ocupat = (RitmLogica.ProcentOcupat(d, dt, mCicluriPeMs) > RitmLogica.PRAG_OCUPAT)
End Function

' Rezumatul pasului pentru Log (gol cand toate tastele au fost scurte) si statistica de la zero.
Public Function RezumatPas() As String
    RezumatPas = RitmLogica.RezumatRitm(mTaste, mMaxMs, mTastaMax, mLimite, mFaraLucru, PRAG_LOG_MS)
    ResetPas
End Function

' Ritmul a trecut pe simplu in rularea asta (o singura data in Log): motivul, apoi gol.
Public Function MotivSimpluNou() As String
    If mFaraProcesor And Not mMotivAnuntat Then
        mMotivAnuntat = True
        MotivSimpluNou = "ritm SAP simplu de acum: " & mMotivSimplu & " (PauzaTasteMs si fereastra din fata stabila)"
    End If
End Function

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Sub ResetPas()
    mTaste = 0
    mMaxMs = 0
    mTastaMax = ""
    mLimite = 0
    mFaraLucru = 0
End Sub

Private Function LinisteMs() As Long
    LinisteMs = RitmLogica.LinisteTasta(CLng(Val(Setari.CfgOptional("LinisteTastaMs", CStr(RitmLogica.LINISTE_TASTA_IMPLICITA)))), mPrudent)
End Function

Private Function MaxMs() As Long
    MaxMs = CLng(Val(Setari.CfgOptional("AsteptareTastaMaxMs", CStr(RitmLogica.ASTEPTARE_TASTA_MAX))))
    If MaxMs < 200 Then MaxMs = RitmLogica.ASTEPTARE_TASTA_MAX
End Function

Private Sub AsteaptaProcesor(ByVal h As LongPtr, ByVal tasta As String, ByVal cuTasta As Boolean)
    Dim t0 As Double, acum As Double, tLiniste As Double, tFer As Double, tPrec As Double, tPompa As Double
    Dim f As LongPtr, fPrec As LongPtr
    Dim d As Double
    Dim aLucrat As Boolean
    Dim stare As String
    Dim liniste As Long, limita As Long

    liniste = LinisteMs()
    limita = MaxMs()
    t0 = Cronometru()
    tLiniste = t0
    tFer = t0
    tPrec = t0
    tPompa = t0
    fPrec = GetForegroundWindow()
    aLucrat = Not cuTasta                  ' fara tasta nu am ce astepta sa ia din coada
    Do
        Sleep 5
        Tastatura.VerificaOprire
        acum = Cronometru()
        f = GetForegroundWindow()
        If f <> fPrec Or f = 0 Then
            fPrec = f
            tFer = acum
        End If
        d = CicluriNoi(h, f)
        If d > ZGOMOT_CICLURI Then aLucrat = True
        If RitmLogica.ProcentOcupat(d, (acum - tPrec) * 1000#, mCicluriPeMs) > RitmLogica.PRAG_OCUPAT Then tLiniste = acum
        tPrec = acum
        stare = RitmLogica.StareTasta((acum - t0) * 1000#, (acum - tLiniste) * 1000#, (acum - tFer) * 1000#, _
                                      aLucrat, liniste, limita)
        If stare = RitmLogica.GATA Or stare = RitmLogica.GATA_FARA_LUCRU Then
            If RaspundeRepede(h) Then Exit Do
            tLiniste = Cronometru()          ' SAP inca era ocupat: mai astept linistea
        ElseIf stare = RitmLogica.LIMITA Then
            Exit Do
        End If
        If acum - tPompa > 0.25 Then
            PompaMesaje
            tPompa = Cronometru()
        End If
    Loop
    If Not cuTasta Then Exit Sub

    Noteaza tasta, (Cronometru() - t0) * 1000#
    If stare = RitmLogica.LIMITA Then
        mLimite = mLimite + 1
        mLimiteLaRand = mLimiteLaRand + 1
        If mLimiteLaRand >= LIMITE_OPRIRE Then TreciPeSimplu "SAP a parut ocupat " & LIMITE_OPRIRE & " taste la rand"
    Else
        mLimiteLaRand = 0
    End If
    If stare = RitmLogica.GATA_FARA_LUCRU Then
        mFaraLucru = mFaraLucru + 1
        mFaraLucruLaRand = mFaraLucruLaRand + 1
        If mFaraLucruLaRand >= FARA_LUCRU_OPRIRE Then TreciPeSimplu "procesorul firului SAP nu arata lucru dupa taste"
    ElseIf stare = RitmLogica.GATA Then
        mFaraLucruLaRand = 0
    End If
End Sub

' Ritm simplu: pauza veche intre taste, apoi fereastra din fata stabila si SAP care raspunde.
Private Sub AsteaptaSimplu(ByVal h As LongPtr, ByVal tasta As String)
    Dim t0 As Double, acum As Double, tFer As Double
    Dim f As LongPtr, fPrec As LongPtr

    t0 = Cronometru()
    Sleep Setari.CfgNum("PauzaTasteMs")
    fPrec = GetForegroundWindow()
    tFer = Cronometru()
    Do
        Tastatura.VerificaOprire
        acum = Cronometru()
        f = GetForegroundWindow()
        If f <> fPrec Or f = 0 Then
            fPrec = f
            tFer = acum
        End If
        If (acum - tFer) * 1000# >= STABIL_SIMPLU_MS Then
            If RaspundeRepede(h) Then Exit Do
        End If
        If (acum - t0) * 1000# >= MAX_SIMPLU_MS Then Exit Do
        Sleep 10
    Loop
    If Len(tasta) > 0 Then Noteaza tasta, (Cronometru() - t0) * 1000#
End Sub

Private Sub Noteaza(ByVal tasta As String, ByVal ms As Double)
    mTaste = mTaste + 1
    If ms > mMaxMs Then
        mMaxMs = ms
        mTastaMax = tasta
    End If
End Sub

Private Sub TreciPeSimplu(ByVal motiv As String)
    mFaraProcesor = True
    mMotivSimplu = motiv
End Sub

' SAP e inapoi in bucla lui de mesaje: raspunde repede la WM_NULL.
Private Function RaspundeRepede(ByVal h As LongPtr) As Boolean
    Dim t As Double
    Dim rez As LongPtr

    If h = 0 Then Exit Function
    t = Cronometru()
    If SendMessageTimeoutW(h, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, RASPUNS_TIMEOUT_MS, rez) = 0 Then Exit Function
    RaspundeRepede = ((Cronometru() - t) * 1000# < RASPUNS_LENT_MS)
End Function

' Ciclurile noi ale firelor ferestrei h si ale ferestrei din fata f (daca e alt fir al aceluiasi proces,
' de ex. lista de istoric), de la ultima citire a fiecaruia.
Private Function CicluriNoi(ByVal h As LongPtr, ByVal f As LongPtr) As Double
    Dim firH As Long, firF As Long

    firH = FirFereastra(h)
    CicluriNoi = CicluriFir(firH)
    If f <> 0 And f <> h Then
        If SapNavigare.AcelasiProces(f, h) Then
            firF = FirFereastra(f)
            If firF <> 0 And firF <> firH Then CicluriNoi = CicluriNoi + CicluriFir(firF)
        End If
    End If
End Function

Private Function FirFereastra(ByVal h As LongPtr) As Long
    Dim pid As Long

    If h = 0 Then Exit Function
    FirFereastra = GetWindowThreadProcessId(h, pid)
End Function

' Ciclurile firului de la ultima citire (0 la prima citire sau daca nu se poate citi).
Private Function CicluriFir(ByVal fir As Long) As Double
    Dim i As Long
    Dim c As Currency
    Dim v As Double

    If fir = 0 Then Exit Function
    i = IndexFir(fir)
    If i = 0 Then Exit Function
    If QueryThreadCycleTime(mFirH(i), c) = 0 Then Exit Function
    v = CDbl(c) * 10000#
    If mFirCicluri(i) > 0 And v >= mFirCicluri(i) Then CicluriFir = v - mFirCicluri(i)
    mFirCicluri(i) = v
    mFirTimp(i) = Cronometru()
End Function

' Locul firului in cache (il deschide la prima folosire). 0 = nu se poate deschide.
Private Function IndexFir(ByVal fir As Long) As Long
    Dim i As Long
    Dim h As LongPtr

    If fir = 0 Then Exit Function
    AsiguraFire
    For i = 1 To MAX_FIRE
        If mFirId(i) = fir And mFirH(i) <> 0 Then
            IndexFir = i
            Exit Function
        End If
    Next i
    h = OpenThread(THREAD_QUERY_LIMITED_INFORMATION, 0, fir)
    If h = 0 Then Exit Function
    mUrmatorFir = (mUrmatorFir Mod MAX_FIRE) + 1
    i = mUrmatorFir
    If mFirH(i) <> 0 Then CloseHandle mFirH(i)
    mFirId(i) = fir
    mFirH(i) = h
    mFirCicluri(i) = 0
    mFirTimp(i) = Cronometru()
    IndexFir = i
End Function

Private Sub AsiguraFire()
    If mFireGata Then Exit Sub
    ReDim mFirId(1 To MAX_FIRE)
    ReDim mFirH(1 To MAX_FIRE)
    ReDim mFirCicluri(1 To MAX_FIRE)
    ReDim mFirTimp(1 To MAX_FIRE)
    mFireGata = True
End Sub

Private Sub InchideFire()
    Dim i As Long

    AsiguraFire
    For i = 1 To MAX_FIRE
        If mFirH(i) <> 0 Then CloseHandle mFirH(i)
        mFirH(i) = 0
        mFirId(i) = 0
        mFirCicluri(i) = 0
        mFirTimp(i) = 0
    Next i
End Sub

' Cate cicluri face un nucleu intr-o milisecunda: firul Excel lucreaza CALIBRARE_MS fara pauza.
Private Sub Calibreaza()
    Dim c0 As Currency, c1 As Currency
    Dim t0 As Double, t1 As Double
    Dim x As Long
    Dim hEu As LongPtr

    On Error GoTo Esec
    mCicluriPeMs = -1
    mMotivSimplu = "Windows nu da ciclurile de procesor"
    hEu = GetCurrentThread()
    If QueryThreadCycleTime(hEu, c0) = 0 Then Exit Sub
    t0 = Cronometru()
    Do
        x = (x + 1) Mod 1000
        t1 = Cronometru()
    Loop While (t1 - t0) * 1000# < CALIBRARE_MS
    If QueryThreadCycleTime(hEu, c1) = 0 Then Exit Sub
    If t1 <= t0 Then Exit Sub
    mCicluriPeMs = (CDbl(c1) - CDbl(c0)) * 10000# / ((t1 - t0) * 1000#)
    If mCicluriPeMs < CICLURI_MINIME_PE_MS Then mCicluriPeMs = CICLURI_MINIME_PE_MS
    mMotivSimplu = ""
    Exit Sub
Esec:
    mCicluriPeMs = -1
    mMotivSimplu = "Windows nu da ciclurile de procesor"
End Sub
