Attribute VB_Name = "SapServer"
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
'  SapServer (v4.03, doar Windows, doar citeste) - cand a raspuns serverul
'  SAP dupa ENTER / F-uri. Firul SAP sta liber cat asteapta serverul, deci
'  procesorul nu spune nimic; contoarele I/O ale procesului SAP Logon
'  (GetProcessIoCounters, fara drepturi de admin) da: reteaua (Winsock)
'  apare la "alte I/O", fisierele la citiri / scrieri.
'  Inainte de tasta: contoarele de plecare. In asteptarile din SapNavigare:
'  Esantion (sub o microsecunda). Config ServerContoare:
'    MASOARA (implicit) = doar un rand in Log la pasul urmator (raspunsul,
'      ultima I/O, cat s-a asteptat), ca sa vedem pe Windows ce arata;
'    DA = in plus, cu mouse-ul in alta parte, ecranul nou e asezat cand
'      serverul a raspuns, I/O e linistit si procesorul SAP la fel, fara
'      toata PauzaPasMs (niciodata la pasii care creeaza documente);
'    NU = nimic.
' =====================================================================

Private Type IO_CONTOARE                         ' IO_COUNTERS: 6 x ULONGLONG (Currency = 8 octeti, / 10000)
    CitiriOp As Currency
    ScrieriOp As Currency
    AlteOp As Currency
    CitiriOcteti As Currency
    ScrieriOcteti As Currency
    AlteOcteti As Currency
End Type

Private Declare PtrSafe Function GetProcessIoCounters Lib "kernel32" (ByVal hProcess As LongPtr, ByRef lpIoCounters As IO_CONTOARE) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
        ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000
Private Const SCARA_CURRENCY As Double = 10000#

Private mMod As String               ' NU / MASOARA / DA (citit la StartRulare)
Private mPid As Long
Private mProces As LongPtr           ' handle doar pentru citirea contoarelor
Private mMarcat As Boolean           ' o tasta catre server, inca neraportata in Log
Private mRaportat As Boolean
Private mTasta As String
Private mBaza As IO_CONTOARE         ' inainte de tasta
Private mUltim As IO_CONTOARE        ' ultimul esantion
Private mT0 As Double                ' momentul tastei
Private mTUltimaIO As Double         ' primul esantion cu contoarele schimbate (ultima data)
Private mTRaspuns As Double          ' primul esantion cu raspunsul serverului (0 = inca nu)

' La START (o data pe tichet): Config si contoarele de la zero.
Public Sub StartRulare()
    InchideProces
    mMarcat = False
    mRaportat = False
    mMod = RitmLogica.ModServer(Setari.CfgOptional("ServerContoare", RitmLogica.SERVER_MASOARA))
End Sub

Public Sub StopRulare()
    InchideProces
    mMarcat = False
End Sub

' Pentru Log, la START.
Public Function DescriereStart() As String
    Select Case mMod
        Case RitmLogica.SERVER_DA
            DescriereStart = "server SAP: dupa ENTER / F-uri citesc contoarele I/O ale SAP Logon si, cu mouse-ul in alta parte, " & _
                             "ecranul e gata cand serverul a raspuns si totul e linistit (Config ServerContoare = DA)"
        Case RitmLogica.SERVER_MASOARA
            DescriereStart = "server SAP: dupa ENTER / F-uri masor contoarele I/O ale SAP Logon, doar pentru Log " & _
                             "(Config ServerContoare = MASOARA)"
    End Select
End Function

' Tasta merge la server (nu e locala) si fereastra e SAP?
Public Function PentruTasta(ByVal h As LongPtr, ByVal tasta As String) As Boolean
    Dim clasa As String

    If h = 0 Or Len(mMod) = 0 Or mMod = RitmLogica.SERVER_NU Then Exit Function
    If RitmLogica.TastaLocala(tasta) Then Exit Function
    clasa = ClasaFereastra(h)
    PentruTasta = Potriveste(clasa, Setari.CfgOptional("SapClase", "SAP_FRONTEND_SESSION"), True) Or _
                  Potriveste(clasa, Setari.CfgOptional("PopupClase", "#32770"), True)
End Function

' Chiar inainte de tasta: contoarele de plecare ale procesului ferestrei h.
Public Sub InainteDeTasta(ByVal h As LongPtr, ByVal tasta As String)
    Dim pid As Long

    mMarcat = False
    On Error GoTo Gata
    GetWindowThreadProcessId h, pid
    If pid = 0 Then Exit Sub
    If pid <> mPid Then
        InchideProces
        mProces = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
        If mProces = 0 Then Exit Sub
        mPid = pid
    End If
    If GetProcessIoCounters(mProces, mBaza) = 0 Then Exit Sub
    mUltim = mBaza
    mT0 = Cronometru()
    mTUltimaIO = mT0
    mTRaspuns = 0
    mTasta = tasta
    mMarcat = True
    mRaportat = False
Gata:
End Sub

' In buclele de asteptare: un esantion al contoarelor.
Public Sub Esantion()
    Dim c As IO_CONTOARE
    Dim acum As Double

    If Not mMarcat Then Exit Sub
    On Error GoTo Gata
    If GetProcessIoCounters(mProces, c) = 0 Then Exit Sub
    acum = Cronometru()
    If c.CitiriOp <> mUltim.CitiriOp Or c.ScrieriOp <> mUltim.ScrieriOp Or c.AlteOp <> mUltim.AlteOp Or _
       c.CitiriOcteti <> mUltim.CitiriOcteti Or c.ScrieriOcteti <> mUltim.ScrieriOcteti Or c.AlteOcteti <> mUltim.AlteOcteti Then
        mTUltimaIO = acum
        mUltim = c
    End If
    If mTRaspuns = 0 Then
        If RitmLogica.RaspunsServer(Dif(c.AlteOp, mBaza.AlteOp), Dif(c.AlteOcteti, mBaza.AlteOcteti)) Then mTRaspuns = acum
    End If
Gata:
End Sub

' Config DA: serverul a raspuns dupa ultima tasta si I/O e linistit de linisteMs.
Public Function RaspunsGata(ByVal linisteMs As Long) As Boolean
    If mMod <> RitmLogica.SERVER_DA Or Not mMarcat Then Exit Function
    Esantion
    RaspunsGata = RitmLogica.ServerLinistit(mTRaspuns > 0, (Cronometru() - mTUltimaIO) * 1000#, linisteMs)
End Function

' Pentru Log, o data dupa fiecare tasta catre server ("" = nimic nou).
Public Function Descriere() As String
    Dim acum As Double

    If Not mMarcat Or mRaportat Then Exit Function
    Esantion
    acum = Cronometru()
    mRaportat = True
    Descriere = RitmLogica.TextServer(mTasta, IIf(mTRaspuns > 0, mTRaspuns - mT0, -1#), mTUltimaIO - mT0, acum - mT0, _
                                      Dif(mUltim.AlteOp, mBaza.AlteOp), Dif(mUltim.AlteOcteti, mBaza.AlteOcteti), _
                                      Dif(mUltim.CitiriOp, mBaza.CitiriOp), Dif(mUltim.CitiriOcteti, mBaza.CitiriOcteti), _
                                      Dif(mUltim.ScrieriOp, mBaza.ScrieriOp), Dif(mUltim.ScrieriOcteti, mBaza.ScrieriOcteti))
End Function

Private Function Dif(ByVal acum As Currency, ByVal baza As Currency) As Double
    Dif = CDbl(acum - baza) * SCARA_CURRENCY
End Function

Private Sub InchideProces()
    On Error Resume Next
    If mProces <> 0 Then CloseHandle mProces
    mProces = 0
    mPid = 0
    On Error GoTo 0
End Sub
