Attribute VB_Name = "Clipboard"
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
'  Clipboard - pune si citeste text (Unicode) prin Windows API.
'  Nu foloseste MSForms.DataObject, care da erori pe Windows 10/11.
'
'  Proprietarul clipboardului este o fereastra ascunsa a robotului
'  (fereastra "doar pentru mesaje"), nu fereastra Excel: asa Excel nu
'  primeste mesajele de clipboard ca si cum ar fi copiat el ceva.
'  Fiecare apel catre Windows e cronometrat; daca tine Excel ocupat
'  peste 0,3 s, apare in Log un rand "LENT:" cu detaliile.
' =====================================================================

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal uFormat As Long) As LongPtr
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal uFormat As Long) As Long
Private Declare PtrSafe Function GetClipboardOwner Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetClipboardViewer Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetOpenClipboardWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, _
    ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, _
    ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, _
    ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
    ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function QueryFullProcessImageNameW Lib "kernel32" (ByVal hProcess As LongPtr, ByVal dwFlags As Long, _
    ByVal lpExeName As LongPtr, ByRef lpdwSize As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

Private Const CF_UNICODETEXT As Long = 13
Private Const GHND As Long = &H42                   ' memorie mutabila, initializata cu zero
Private Const HWND_MESSAGE As Long = -3             ' parinte pentru o fereastra doar pentru mesaje
Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000
Private Const PRAG_LENT As Double = 0.3             ' secunde

Private mFereastra As LongPtr       ' fereastra ascunsa a robotului (proprietarul clipboardului)
Private mDetalii As String          ' cat a durat fiecare apel, pentru randul "LENT:"

' ---------------------------------------------------------------------
'  Pune textul in clipboard. Nu il mai reciteste imediat dupa: recitirea
'  era inca o deschidere a clipboardului, pe firul pe care ruleaza Excel.
' ---------------------------------------------------------------------
Public Sub Pune(ByVal text As String)
    Dim hMem As LongPtr
    Dim P As LongPtr
    Dim nOcteti As LongPtr
    Dim anterior As LongPtr
    Dim t0 As Double, t As Double

    nOcteti = (Len(text) + 1) * 2
    hMem = GlobalAlloc(GHND, nOcteti)
    If hMem = 0 Then Err.Raise ERR_CLIPBOARD, "Clipboard", "Nu am putut aloca memorie pentru clipboard."

    P = GlobalLock(hMem)
    If P = 0 Then
        GlobalFree hMem
        Err.Raise ERR_CLIPBOARD, "Clipboard", "Nu am putut bloca memoria pentru clipboard."
    End If
    If Len(text) > 0 Then CopyMemory P, StrPtr(text), CLngPtr(Len(text)) * 2
    GlobalUnlock hMem

    t0 = Cronometru()
    mDetalii = ""
    If Not Deschide() Then
        GlobalFree hMem
        NoteazaDaca "punere in clipboard", t0, 0
        Err.Raise ERR_CLIPBOARD, "Clipboard", "Clipboardul este ocupat de alt program" & ProgramCuClipboardDeschis() & "."
    End If

    anterior = GetClipboardOwner()
    t = Cronometru()
    EmptyClipboard
    Masoara "golire", t

    t = Cronometru()
    If SetClipboardData(CF_UNICODETEXT, hMem) = 0 Then
        CloseClipboard
        GlobalFree hMem
        Err.Raise ERR_CLIPBOARD, "Clipboard", "Nu am putut scrie in clipboard."
    End If
    Masoara "scriere", t
    ' din acest punct memoria apartine sistemului: nu se mai elibereaza aici

    t = Cronometru()
    CloseClipboard
    Masoara "inchidere", t

    NoteazaDaca "punere in clipboard (" & Len(text) & " caractere)", t0, anterior
End Sub

' ---------------------------------------------------------------------
'  Citeste textul din clipboard ("" daca nu contine text).
' ---------------------------------------------------------------------
Public Function Citeste() As String
    Dim h As LongPtr
    Dim P As LongPtr
    Dim n As Long
    Dim s As String

    If IsClipboardFormatAvailable(CF_UNICODETEXT) = 0 Then Exit Function

    mDetalii = ""
    If Not Deschide() Then
        Err.Raise ERR_CLIPBOARD, "Clipboard", "Clipboardul este ocupat de alt program" & ProgramCuClipboardDeschis() & "."
    End If

    h = GetClipboardData(CF_UNICODETEXT)
    If h <> 0 Then
        P = GlobalLock(h)
        If P <> 0 Then
            n = lstrlenW(P)
            If n > 0 Then
                s = String$(n, vbNullChar)
                CopyMemory StrPtr(s), P, CLngPtr(n) * 2
            End If
            GlobalUnlock h
        End If
    End If
    CloseClipboard

    Citeste = s
End Function

' ---------------------------------------------------------------------
'  Goleste clipboardul.
' ---------------------------------------------------------------------
Public Sub Goleste()
    mDetalii = ""
    If Not Deschide() Then
        Err.Raise ERR_CLIPBOARD, "Clipboard", "Clipboardul este ocupat de alt program" & ProgramCuClipboardDeschis() & "."
    End If
    EmptyClipboard
    CloseClipboard
End Sub

' ---------------------------------------------------------------------
'  Asteapta pana apare text in clipboard (dupa un Ctrl+C) si il intoarce.
' ---------------------------------------------------------------------
Public Function AsteaptaText(ByVal timeoutSec As Double) As String
    Dim t0 As Double
    Dim s As String

    t0 = Cronometru()
    Do
        s = Citeste()
        If Len(s) > 0 Then
            AsteaptaText = s
            Exit Function
        End If
        If Cronometru() - t0 > timeoutSec Then
            Err.Raise ERR_CLIPBOARD, "Clipboard", "Dupa copiere, clipboardul a ramas gol."
        End If
        PompaMesaje
        Sleep 50
    Loop
End Function

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Function Deschide() As Boolean
    Dim i As Long
    Dim t As Double

    t = Cronometru()
    For i = 1 To 20
        If OpenClipboard(Proprietar()) <> 0 Then
            Deschide = True
            Exit For
        End If
        Sleep 25
    Next i
    Masoara "deschidere" & IIf(i > 1, " (" & IIf(i > 20, 20, i) & " incercari)", ""), t
End Function

' Fereastra ascunsa, doar pentru mesaje (nu apare nicaieri pe ecran).
' Daca Windows nu o poate crea, folosesc fereastra Excel, ca inainte.
Private Function Proprietar() As LongPtr
    Dim clasa As String

    If mFereastra <> 0 Then
        If IsWindow(mFereastra) <> 0 Then
            Proprietar = mFereastra
            Exit Function
        End If
    End If
    clasa = "STATIC"
    mFereastra = CreateWindowExW(0, StrPtr(clasa), 0, 0, 0, 0, 0, 0, HWND_MESSAGE, 0, 0, 0)
    If mFereastra <> 0 Then
        Proprietar = mFereastra
    Else
        Proprietar = Application.hWnd
    End If
End Function

Private Sub Masoara(ByVal ce As String, ByVal t As Double)
    Dim d As Double

    d = Cronometru() - t
    If d >= 0.05 Then
        If Len(mDetalii) > 0 Then mDetalii = mDetalii & ", "
        mDetalii = mDetalii & ce & " " & Format$(d, "0.00")
    End If
End Sub

' Daca toata operatia a durat peste prag: rand "LENT:" cu detaliile si
' cu programele implicate (cine avea clipboardul, cine il urmareste).
Private Sub NoteazaDaca(ByVal ce As String, ByVal t0 As Double, ByVal proprietarAnterior As LongPtr)
    Dim d As Double
    Dim s As String

    d = Cronometru() - t0
    If d < PRAG_LENT Then Exit Sub
    s = ce
    If Len(mDetalii) > 0 Then s = s & " [" & mDetalii & "]"
    If proprietarAnterior <> 0 Then s = s & " [clipboardul era al: " & NumeProgram(proprietarAnterior) & "]"
    If GetClipboardViewer() <> 0 Then s = s & " [il urmareste: " & NumeProgram(GetClipboardViewer()) & "]"
    Jurnal.NotaLenta s, d, PRAG_LENT
End Sub

Private Function ProgramCuClipboardDeschis() As String
    Dim h As LongPtr

    h = GetOpenClipboardWindow()
    If h <> 0 Then ProgramCuClipboardDeschis = " (" & NumeProgram(h) & ")"
End Function

' Numele programului (de ex. EXCEL.EXE) caruia ii apartine fereastra.
Private Function NumeProgram(ByVal h As LongPtr) As String
    Dim pid As Long, n As Long, poz As Long, ok As Long
    Dim hProc As LongPtr
    Dim buf As String

    On Error Resume Next
    NumeProgram = "?"
    If h = 0 Then Exit Function
    GetWindowThreadProcessId h, pid
    If pid = 0 Then Exit Function
    If pid = GetCurrentProcessId() Then
        NumeProgram = "Excel (acest robot)"
        Exit Function
    End If
    hProc = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    If hProc = 0 Then
        NumeProgram = "proces " & pid
        Exit Function
    End If
    n = 520
    buf = String$(n, vbNullChar)
    ok = QueryFullProcessImageNameW(hProc, 0, StrPtr(buf), n)
    If ok <> 0 And n > 0 Then
        buf = Left$(buf, n)
        poz = InStrRev(buf, "\")
        NumeProgram = Mid$(buf, poz + 1)
    Else
        NumeProgram = "proces " & pid
    End If
    CloseHandle hProc
End Function
