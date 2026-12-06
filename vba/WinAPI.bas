Attribute VB_Name = "WinAPI"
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
'  WinAPI - declaratii Windows si functii de citire a ferestrelor.
'  Nimic de aici nu trimite taste si nu modifica nimic.
' =====================================================================

Public Type POINTAPI
    x As Long
    y As Long
End Type

Public Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Public Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare PtrSafe Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Public Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Public Declare PtrSafe Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Public Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Public Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Public Declare PtrSafe Function GetCursorPos Lib "user32" (ByRef lpPoint As POINTAPI) As Long
Public Declare PtrSafe Function MapVirtualKeyW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long) As Long
Public Declare PtrSafe Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As LongPtr)
Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
' v3.79 (N1): ceasul robotului (Cronometru); Currency = 64 de biti, la fel pe Office 32 si 64
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
' v3.78: MessageBox cu timp limita (user32, nedocumentata, dar stabila din Windows XP): intoarce 32000 la expirare
Public Declare PtrSafe Function MessageBoxTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, ByVal uType As Long, ByVal wLanguageId As Integer, ByVal dwMilliseconds As Long) As Long

' ---------------------------------------------------------------------
'  Pentru ASTEAPTA_SCHIMBARE: copia ferestrei de pe ecran (ca o captura
'  de ecran) si cursorul mouse-ului. Doar citire: nu trimite nimic.
' ---------------------------------------------------------------------
Public Type RECTAPI
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Public Type BITMAPINFO32
    bmiHeader As BITMAPINFOHEADER
    bmiColors(0 To 3) As Long
End Type

Public Type CURSORINFOAPI
    cbSize As Long
    flags As Long
    hCursor As LongPtr
    ptScreenPos As POINTAPI
End Type

Public Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As RECTAPI) As Long
Public Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Public Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Public Declare PtrSafe Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As LongPtr, ByVal nWidth As Long, ByVal nHeight As Long) As LongPtr
Public Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal hObject As LongPtr) As LongPtr
Public Declare PtrSafe Function SetStretchBltMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal nStretchMode As Long) As Long
Public Declare PtrSafe Function StretchBlt Lib "gdi32" (ByVal hDestDC As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, _
    ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, ByVal dwRop As Long) As Long
Public Declare PtrSafe Function GetDIBits Lib "gdi32" (ByVal aHDC As LongPtr, ByVal hBitmap As LongPtr, ByVal nStartScan As Long, _
    ByVal nNumScans As Long, ByRef lpBits As Any, ByRef lpBI As BITMAPINFO32, ByVal wUsage As Long) As Long
Public Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Public Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Public Declare PtrSafe Function GetCursorInfo Lib "user32" (ByRef pci As CURSORINFOAPI) As Long
Public Declare PtrSafe Function LoadCursorW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Public Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Public Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

' Coduri de eroare ale robotului
Public Const ERR_OPRIRE As Long = vbObjectError + 1001      ' oprit de utilizator
Public Const ERR_TIMEOUT As Long = vbObjectError + 1002     ' fereastra asteptata nu a aparut
Public Const ERR_FEREASTRA As Long = vbObjectError + 1003   ' alta fereastra in prim-plan
Public Const ERR_CLIPBOARD As Long = vbObjectError + 1004
Public Const ERR_CONFIG As Long = vbObjectError + 1005
Public Const ERR_TASTE As Long = vbObjectError + 1006

Private mFrecventa As Currency      ' v3.79: frecventa ceasului de performanta (0 = necitita, -1 = indisponibil)

Public Const SW_RESTORE As Long = 9

' ---------------------------------------------------------------------
Public Function TitluFereastra(ByVal h As LongPtr) As String
    Dim n As Long
    Dim buf As String

    If h = 0 Then Exit Function
    n = GetWindowTextLengthW(h)
    If n <= 0 Then Exit Function

    buf = String$(n + 1, vbNullChar)
    n = GetWindowTextW(h, StrPtr(buf), n + 1)
    If n > 0 Then TitluFereastra = Left$(buf, n)
End Function

Public Function ClasaFereastra(ByVal h As LongPtr) As String
    Dim n As Long
    Dim buf As String

    If h = 0 Then Exit Function
    buf = String$(256, vbNullChar)
    n = GetClassNameW(h, StrPtr(buf), 256)
    If n > 0 Then ClasaFereastra = Left$(buf, n)
End Function

Public Function DescrieFereastra(ByVal h As LongPtr) As String
    If h = 0 Then
        DescrieFereastra = "(nicio fereastra)"
    Else
        DescrieFereastra = "[" & ClasaFereastra(h) & "] " & TitluFereastra(h)
    End If
End Function

' DoEvents masurat: Excel isi proceseaza mesajele (se redeseneaza, vede
' butonul OPRESTE). Daca a stat mult in ele, apare in Log un rand "LENT:".
Public Sub PompaMesaje()
    Dim t As Double

    t = Cronometru()
    DoEvents
    Jurnal.NotaLenta "Excel ocupat cu propriile mesaje (DoEvents)", Cronometru() - t
End Sub

' Secunde, cu rezolutie de milisecunde, fara salt la miezul noptii.
' v3.79 (N1): ceasul de performanta Windows (un singur numar, creste mereu). Inainte, data si ora erau citite
' separat (Date, apoi Timer): exact la 00:00 diferenta putea sari cu o zi. Fara el (nu se intampla pe Windows), ca inainte.
Public Function Cronometru() As Double
    Dim c As Currency

    If mFrecventa = 0 Then
        If QueryPerformanceFrequency(mFrecventa) = 0 Then mFrecventa = -1
    End If
    If mFrecventa > 0 Then
        If QueryPerformanceCounter(c) <> 0 Then
            Cronometru = CDbl(c) / CDbl(mFrecventa)
            Exit Function
        End If
    End If
    Cronometru = CDbl(Date) * 86400# + CDbl(Timer)
End Function

' Numara ferestrele vizibile, cu titlu, care au exact clasa data
' (si, optional, al caror titlu contine filtruTitlu; variante cu |).
' "prima" primeste handle-ul primei ferestre gasite (daca era 0).
Public Function NumaraFerestre(ByVal clasa As String, ByRef prima As LongPtr, _
                               Optional ByVal filtruTitlu As String = "") As Long
    Dim h As LongPtr
    Dim n As Long

    If Len(clasa) = 0 Then Exit Function

    Do
        h = FindWindowExW(0, h, StrPtr(clasa), 0)
        If h = 0 Then Exit Do
        If IsWindowVisible(h) <> 0 Then
            If Len(TitluFereastra(h)) > 0 And Potriveste(TitluFereastra(h), filtruTitlu, False) Then
                n = n + 1
                If prima = 0 Then prima = h
            End If
        End If
    Loop

    NumaraFerestre = n
End Function

' Adevarat daca "valoare" se potriveste cu una din variantele din "lista"
' (variante despartite prin |). Lista goala se potriveste cu orice.
'   exact = True  -> egalitate (fara diferenta intre litere mari si mici)
'   exact = False -> "valoare" contine varianta
Public Function Potriveste(ByVal valoare As String, ByVal lista As String, ByVal exact As Boolean) As Boolean
    Dim parti() As String
    Dim i As Long
    Dim P As String

    If Len(Trim$(lista)) = 0 Then
        Potriveste = True
        Exit Function
    End If

    parti = Split(lista, "|")
    For i = LBound(parti) To UBound(parti)
        P = Trim$(parti(i))
        If Len(P) > 0 Then
            If exact Then
                If StrComp(valoare, P, vbTextCompare) = 0 Then
                    Potriveste = True
                    Exit Function
                End If
            Else
                If InStr(1, valoare, P, vbTextCompare) > 0 Then
                    Potriveste = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function
