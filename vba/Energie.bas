Attribute VB_Name = "Energie"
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
'  Energie (v4.01, doar Windows) - cat ruleaza robotul (si toata lista de
'  tichete), Windows nu-l incetineste si nu adoarme:
'    - ceasul Windows la 1 ms (timeBeginPeriod): un Sleep 5 dureaza ~5 ms,
'      nu ~15 ms, deci buclele de asteptare (ritmul SAP, ferestrele) se
'      termina imediat ce SAP e gata;
'    - Excel si SAP Logon scoase din economisirea de energie a Windows
'      (SetProcessInformation, ProcessPowerThrottling): pe baterie,
'      Windows 11 incetineste procesele din spate, iar Excel sta in spate
'      cat SAP e in fata;
'    - fara sleep si fara stingerea ecranului (SetThreadExecutionState).
'  La sfarsit (StopRulare) totul revine cum era. Nimic de aici nu cere
'  drepturi de administrator, nu trimite taste si nu muta ferestre; o
'  problema ajunge doar in Log. Config EnergieRulare = NU: ca pana la v4.00.
' =====================================================================

Private Type STARE_ECONOMIE                      ' PROCESS_POWER_THROTTLING_STATE
    Versiune As Long
    Control As Long
    Stare As Long
End Type

Private Declare PtrSafe Function timeBeginPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function timeEndPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function SetThreadExecutionState Lib "kernel32" (ByVal esFlags As Long) As Long
Private Declare PtrSafe Function SetProcessInformation Lib "kernel32" (ByVal hProcess As LongPtr, _
        ByVal ProcessInformationClass As Long, ByRef ProcessInformation As STARE_ECONOMIE, ByVal ProcessInformationSize As Long) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
        ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr

Private Const ES_CONTINUOUS As Long = &H80000000
Private Const ES_SYSTEM_REQUIRED As Long = &H1
Private Const ES_DISPLAY_REQUIRED As Long = &H2
Private Const PROCESS_POWER_THROTTLING As Long = 4      ' ProcessPowerThrottling
Private Const ECONOMIE_VERSIUNE As Long = 1
Private Const ECONOMIE_VITEZA As Long = &H1             ' PROCESS_POWER_THROTTLING_EXECUTION_SPEED
Private Const ECONOMIE_CEAS As Long = &H4               ' PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION
Private Const PROCESS_SET_INFORMATION As Long = &H200
Private Const CEAS_MS As Long = 1

Private mActiv As Boolean          ' StartRulare a pornit (pana la StopRulare)
Private mCeas As Boolean           ' timeBeginPeriod(1) facut: StopRulare face timeEndPeriod(1)
Private mTreaz As Boolean          ' SetThreadExecutionState pus
Private mExcel As Boolean          ' Excel scos din economie
Private mSapPid As Long            ' procesul SAP scos din economie (0 = niciunul)
Private mDescriere As String       ' pentru Log

' La pornirea rularii (si la fiecare tichet al unei liste: a doua oara nu mai face nimic).
Public Sub StartRulare()
    Dim parti As String

    If mActiv Then Exit Sub
    mActiv = True
    mDescriere = ""
    If Not Setari.CfgBoolOptional("EnergieRulare", True) Then
        mDescriere = "Energie: oprita din Config (EnergieRulare = NU)"
        Exit Sub
    End If
    On Error Resume Next
    If timeBeginPeriod(CEAS_MS) = 0 Then mCeas = True
    Err.Clear
    If SetThreadExecutionState(ES_CONTINUOUS Or ES_SYSTEM_REQUIRED Or ES_DISPLAY_REQUIRED) <> 0 Then mTreaz = True
    Err.Clear
    On Error GoTo 0
    mExcel = FaraEconomie(GetCurrentProcess(), True)
    parti = IIf(mCeas, "ceas 1 ms", "ceasul Windows neschimbat") & ", " & _
            IIf(mTreaz, "fara sleep", "sleep-ul Windows neschimbat") & ", " & _
            IIf(mExcel, "Excel fara economie de energie", "Excel: economia de energie neschimbata (Windows prea vechi?)")
    mDescriere = "Energie: " & parti
End Sub

' Procesul SAP al ferestrei h, scos din economie o data pe rulare (la prima aducere a SAP in fata).
Public Sub PentruSap(ByVal h As LongPtr)
    Dim pid As Long
    Dim hp As LongPtr

    If Not mActiv Or h = 0 Then Exit Sub
    If Not Setari.CfgBoolOptional("EnergieRulare", True) Then Exit Sub
    On Error GoTo Gata
    GetWindowThreadProcessId h, pid
    If pid = 0 Or pid = mSapPid Or pid = GetCurrentProcessId() Then Exit Sub
    If mSapPid <> 0 Then RevinoSap                     ' alt SAP Logon (repornit): cel vechi revine
    hp = OpenProcess(PROCESS_SET_INFORMATION, 0, pid)
    If hp = 0 Then
        Jurnal.Scrie "Energie", "SAP (proces " & pid & "): nu am putut scoate SAP din economia de energie (Windows a refuzat); merg mai departe"
        Exit Sub
    End If
    If FaraEconomie(hp, True) Then
        mSapPid = pid
        Jurnal.Scrie "Energie", "SAP (proces " & pid & ") scos din economia de energie a Windows cat ruleaza robotul"
    End If
    CloseHandle hp
Gata:
End Sub

' La sfarsitul rularii (sau al listei), la oprire si la renuntare: totul revine. De mai multe ori = fara efect.
Public Sub StopRulare()
    If Not mActiv Then Exit Sub
    mActiv = False
    On Error Resume Next
    If mCeas Then timeEndPeriod CEAS_MS
    mCeas = False
    If mTreaz Then SetThreadExecutionState ES_CONTINUOUS
    mTreaz = False
    If mExcel Then Call FaraEconomie(GetCurrentProcess(), False)
    mExcel = False
    RevinoSap
    On Error GoTo 0
End Sub

' Pentru Log, la START: o singura data dupa StartRulare ("" = deja scris sau nimic de spus).
Public Function DescriereStart() As String
    DescriereStart = mDescriere
    mDescriere = ""
End Function

Public Function Activ() As Boolean
    Activ = mActiv
End Function

' Procesul SAP inapoi la economia hotarata de Windows.
Private Sub RevinoSap()
    Dim hp As LongPtr

    If mSapPid = 0 Then Exit Sub
    On Error Resume Next
    hp = OpenProcess(PROCESS_SET_INFORMATION, 0, mSapPid)
    If hp <> 0 Then
        Call FaraEconomie(hp, False)
        CloseHandle hp
    End If
    mSapPid = 0
    On Error GoTo 0
End Sub

' scoate = True: procesul nu mai e incetinit si ceasul lui de 1 ms e respectat; False: Windows hotaraste din nou.
' Windows 10 mai vechi nu stie de ceas (ECONOMIE_CEAS): atunci doar viteza.
Private Function FaraEconomie(ByVal hp As LongPtr, ByVal scoate As Boolean) As Boolean
    Dim s As STARE_ECONOMIE

    On Error GoTo Gata
    s.Versiune = ECONOMIE_VERSIUNE
    s.Stare = 0
    If scoate Then
        s.Control = ECONOMIE_VITEZA Or ECONOMIE_CEAS
        If SetProcessInformation(hp, PROCESS_POWER_THROTTLING, s, LenB(s)) <> 0 Then
            FaraEconomie = True
            Exit Function
        End If
        s.Control = ECONOMIE_VITEZA
    Else
        s.Control = 0
    End If
    FaraEconomie = (SetProcessInformation(hp, PROCESS_POWER_THROTTLING, s, LenB(s)) <> 0)
Gata:
End Function
