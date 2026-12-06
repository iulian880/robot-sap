Attribute VB_Name = "Diagnostic"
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
'  Diagnostic ferestre (versiunea 3)
'  Noteaza in foaia "Log" titlul si clasa ferestrei din prim-plan,
'  de fiecare data cand aceasta se schimba.
'  Nu trimite nicio tasta si nu atinge SAP-ul: doar citeste.
'
'  Pornire: butonul "Diagnostic ferestre" din Panou sau
'           "Start inregistrare" din foaia Log
'  Oprire:  butonul "Stop" din Panou / foaia Log,
'           sau tasta Pause, sau automat dupa 30 de minute.
'  Revenirea in Excel NU mai opreste inregistrarea; ferestrele
'  Excelului sunt pur si simplu ignorate.
' =====================================================================

Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const NUME_FOAIE As String = "Log"
Private Const DURATA_MAX_SEC As Long = 1800     ' se opreste singur dupa 30 de minute
Private Const PAUZA_MS As Long = 200            ' cat de des verifica fereastra
Private Const VK_PAUSE As Long = 19

Private mRuleaza As Boolean
Private mOprit As Boolean

' ---------------------------------------------------------------------
'  Porneste inregistrarea.
' ---------------------------------------------------------------------
Public Sub InregistreazaFerestre()
    Dim ws As Worksheet
    Dim rand As Long
    Dim h As LongPtr
    Dim titlu As String, clasa As String
    Dim cheie As String, ultimaCheie As String
    Dim tStart As Date
    Dim motiv As String
    Dim sistem As String

    If mRuleaza Then Exit Sub       ' ruleaza deja: al doilea click nu face nimic

    Set ws = FoaieLog()
    ws.Activate

    If MsgBox("Dupa OK, treci in SAP si parcurge ecranele." & vbCrLf & vbCrLf & _
              "Cand ai terminat, apasa butonul ""Stop inregistrare"" din foaia Log " & _
              "(sau tasta Pause)." & vbCrLf & _
              "Se opreste singur dupa " & DURATA_MAX_SEC \ 60 & " minute.", _
              vbOKCancel + vbInformation, "Diagnostic ferestre") <> vbOK Then Exit Sub

    sistem = Setari.ProfilActivSigur()
    mOprit = False
    mRuleaza = True
    tStart = Now
    motiv = "timp expirat"
    Application.StatusBar = "Inregistrare ferestre in curs... (Stop inregistrare sau Pause pentru oprire)"

    Do
        If mOprit Then
            motiv = "butonul Stop"
            Exit Do
        End If
        If (GetAsyncKeyState(VK_PAUSE) And &H8000) <> 0 Then
            motiv = "tasta Pause"
            Exit Do
        End If

        h = GetForegroundWindow()
        clasa = ClasaFereastra(h)
        titlu = TitluFereastra(h)

        If Not EsteFereastraExcel(clasa) Then
            cheie = clasa & "|" & titlu
            If cheie <> ultimaCheie Then
                ' daca o celula este in editare, scrierea esueaza;
                ' in acest caz incerc din nou la urmatoarea verificare
                On Error Resume Next
                rand = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
                If rand <= Foi.RAND_CAP_LOG Then rand = Foi.RAND_CAP_LOG + 1
                ws.Cells(rand, 1).Resize(1, 5).Value = Array(Now, sistem, clasa, titlu, "Diagnostic")
                If Err.Number = 0 Then ultimaCheie = cheie
                Err.Clear
                On Error GoTo 0
            End If
        End If

        DoEvents
        Sleep PAUZA_MS
    Loop While (Now - tStart) * 86400# < DURATA_MAX_SEC

    mRuleaza = False
    Application.StatusBar = False

    On Error Resume Next
    ws.Activate
    On Error GoTo 0

    MsgBox "Inregistrare oprita (" & motiv & ")." & vbCrLf & _
           "Ferestrele sunt in foaia """ & NUME_FOAIE & """.", _
           vbInformation, "Diagnostic ferestre"
End Sub

' ---------------------------------------------------------------------
'  Opreste inregistrarea (butonul "Stop inregistrare").
' ---------------------------------------------------------------------
Public Sub OpresteInregistrarea()
    If mRuleaza Then
        mOprit = True
    Else
        MsgBox "Inregistrarea nu este pornita.", vbInformation, "Diagnostic ferestre"
    End If
End Sub

' ---------------------------------------------------------------------
'  Goleste foaia Log (pastreaza capul de tabel si butoanele).
' ---------------------------------------------------------------------
Public Sub GolesteLog()
    Dim ws As Worksheet
    Dim ultim As Long

    If mRuleaza Then
        MsgBox "Opreste intai inregistrarea.", vbExclamation, "Diagnostic ferestre"
        Exit Sub
    End If

    Set ws = FoaieLog()
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim > Foi.RAND_CAP_LOG Then
        ws.Range(ws.Cells(Foi.RAND_CAP_LOG + 1, 1), ws.Cells(ultim, Foi.L_NR_COL)).ClearContents
    End If
End Sub

' ---------------------------------------------------------------------
'  Functii ajutatoare
' ---------------------------------------------------------------------
Private Function TitluFereastra(ByVal h As LongPtr) As String
    Dim n As Long
    Dim buf As String

    If h = 0 Then Exit Function
    n = GetWindowTextLengthW(h)
    If n <= 0 Then Exit Function

    buf = String$(n + 1, vbNullChar)
    n = GetWindowTextW(h, StrPtr(buf), n + 1)
    If n > 0 Then TitluFereastra = Left$(buf, n)
End Function

Private Function ClasaFereastra(ByVal h As LongPtr) As String
    Dim n As Long
    Dim buf As String

    If h = 0 Then Exit Function
    buf = String$(256, vbNullChar)
    n = GetClassNameW(h, StrPtr(buf), 256)
    If n > 0 Then ClasaFereastra = Left$(buf, n)
End Function

Private Function EsteFereastraExcel(ByVal clasa As String) As Boolean
    ' XLMAIN = fereastra Excel, wndclass_desked_gsk = editorul VBA
    EsteFereastraExcel = (clasa = "XLMAIN" Or clasa = "wndclass_desked_gsk")
End Function

Private Function FoaieLog() As Worksheet
    Foi.AsiguraLog
    Set FoaieLog = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
End Function
