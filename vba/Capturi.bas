Attribute VB_Name = "Capturi"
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
'  Capturi - capturi de ecran ale ferestrei SAP in timpul inregistrarii
'  ("Invata sistem nou", "Invata diferenta") si al rularii cu poze, si
'  arhiva .zip cu ele, pentru interpretare.
'  Salveaza JPEG cu GDI+ (parte din Windows). Doar citeste ecranul.
'  Un popup se fotografiaza impreuna cu fereastra SAP de sub el (toata).
'
'  Unde: <Downloads>\Robot SAP inregistrari\<data_ora>\
'        0012_TASTA_ENTER.jpg, 0013_FEREASTRA.jpg, ...
'        inregistrare.txt (foaia Inregistrare), propunere.txt (foaia Propunere)
'        <Downloads>\Robot SAP rulari\<data_ora>\  (rularea cu poze)
'  Arhiva: <data_ora>.zip langa dosar.
' =====================================================================

Private Type GUIDAPI
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type GDIPLUSINTRARE
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (ByRef token As LongPtr, ByRef intrare As GDIPLUSINTRARE, ByVal iesire As LongPtr) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
Private Declare PtrSafe Function GdipCreateBitmapFromHBITMAP Lib "gdiplus" (ByVal hbm As LongPtr, ByVal hpal As LongPtr, ByRef imagine As LongPtr) As Long
Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus" (ByVal imagine As LongPtr, ByVal fisier As LongPtr, ByRef codec As GUIDAPI, ByVal parametri As LongPtr) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal imagine As LongPtr) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal text As LongPtr, ByRef clsid As GUIDAPI) As Long
Private Declare PtrSafe Function BitBlt Lib "gdi32" (ByVal hDestDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, _
    ByVal nHeight As Long, ByVal hSrcDC As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
' marcajul click-ului: cerc rosu cu cruce (sageata mouse-ului nu apare in capturi)
Private Declare PtrSafe Function CreatePen Lib "gdi32" (ByVal fnPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As LongPtr
Private Declare PtrSafe Function Ellipse Lib "gdi32" (ByVal hDC As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As Long
Private Declare PtrSafe Function MoveToEx Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpPoint As LongPtr) As Long
Private Declare PtrSafe Function LineTo Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Function GetStockObject Lib "gdi32" (ByVal fnObject As Long) As LongPtr
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" (ByVal hDC As LongPtr, ByRef pbmi As BITMAPINFOHEADER, _
        ByVal iUsage As Long, ByRef ppvBits As LongPtr, ByVal hSection As LongPtr, ByVal dwOffset As Long) As LongPtr

Private Const SRCCOPY As Long = &HCC0020
Private Const CAPTUREBLT As Long = &H40000000
Private Const CODEC_JPEG As String = "{557CF401-1A04-11D3-9A73-0000F81EF32E}"
Private Const MAX_CAPTURI As Long = 800          ' siguranta: cam 100-150 MB
Private Const PS_SOLID As Long = 0
Private Const NULL_BRUSH As Long = 5
Private Const GW_OWNER As Long = 4
Private Const SM_XVIRTUALSCREEN As Long = 76
Private Const SM_YVIRTUALSCREEN As Long = 77
Private Const SM_CXVIRTUALSCREEN As Long = 78
Private Const SM_CYVIRTUALSCREEN As Long = 79
Private Const DIB_RGB_COLORS As Long = 0
Private Const BI_RGB As Long = 0
Private Const BITI_CUTIE As Integer = 16          ' cutia neagra (v4.02): 16 biti pe pixel, jumatate din memorie

Private mToken As LongPtr
Private mPornit As Boolean
Private mJpeg As GUIDAPI
Private mDosar As String
Private mNr As Long

' ---------------------------------------------------------------------
'  Pornire / oprire (o data pe inregistrare)
' ---------------------------------------------------------------------
Public Function Initializeaza(ByVal dosar As String) As Boolean
    Dim intrare As GDIPLUSINTRARE

    On Error GoTo Esec
    Inchide
    CreeazaDosar dosar
    intrare.GdiplusVersion = 1
    If GdiplusStartup(mToken, intrare, 0) <> 0 Then Exit Function
    If CLSIDFromString(StrPtr(CODEC_JPEG), mJpeg) <> 0 Then
        GdiplusShutdown mToken
        Exit Function
    End If
    mDosar = dosar
    mNr = 0
    mPornit = True
    Initializeaza = True
    Exit Function
Esec:
    mPornit = False
End Function

Public Sub Inchide()
    If mPornit Then GdiplusShutdown mToken
    mPornit = False
End Sub

' ---------------------------------------------------------------------
'  Captura ferestrei h, la rezolutia ecranului, ca JPEG. Un popup (fereastra
'  cu proprietar) se fotografiaza impreuna cu fereastra SAP de sub el: se
'  vede tot ecranul, cu popup-ul deasupra.
'  marcajX, marcajY: unde ai dat click (fata de coltul ferestrei h); acolo
'  se deseneaza un cerc rosu. Intoarce numele fisierului ("" daca nu).
' ---------------------------------------------------------------------
Public Function Salveaza(ByVal h As LongPtr, ByVal nume As String, _
                         Optional ByVal marcajX As Long = -1, Optional ByVal marcajY As Long = -1) As String
    Dim r As RECTAPI, rf As RECTAPI
    Dim x0 As Long, y0 As Long, x1 As Long, y1 As Long
    Dim w As Long, ht As Long, mx As Long, my As Long
    Dim hSub As LongPtr
    Dim dcEcran As LongPtr, dcMem As LongPtr, bmp As LongPtr, vechi As LongPtr, imagine As LongPtr
    Dim fisier As String

    On Error GoTo Final
    If Not mPornit Or h = 0 Or mNr >= MAX_CAPTURI Then Exit Function
    If GetWindowRect(h, r) = 0 Then Exit Function
    x0 = r.Left: y0 = r.Top: x1 = r.Right: y1 = r.Bottom
    ' popup: si fereastra de sub el (proprietarul), toata
    hSub = FereastraDeSub(h)
    If hSub <> 0 Then
        If GetWindowRect(hSub, rf) <> 0 Then
            If rf.Left < x0 Then x0 = rf.Left
            If rf.Top < y0 Then y0 = rf.Top
            If rf.Right > x1 Then x1 = rf.Right
            If rf.Bottom > y1 Then y1 = rf.Bottom
        End If
    End If
    ' doar cat se vede pe ecran (o fereastra maximizata iese putin in afara)
    LimiteazaLaEcran x0, y0, x1, y1
    w = x1 - x0
    ht = y1 - y0
    If w <= 0 Or ht <= 0 Then Exit Function
    mx = -1: my = -1
    If marcajX >= 0 And marcajY >= 0 Then
        mx = r.Left + marcajX - x0
        my = r.Top + marcajY - y0
    End If

    dcEcran = GetDC(0)
    If dcEcran = 0 Then Exit Function
    dcMem = CreateCompatibleDC(dcEcran)
    bmp = CreateCompatibleBitmap(dcEcran, w, ht)
    vechi = SelectObject(dcMem, bmp)
    BitBlt dcMem, 0, 0, w, ht, dcEcran, x0, y0, SRCCOPY Or CAPTUREBLT
    If mx >= 0 And my >= 0 And mx < w And my < ht Then Marcheaza dcMem, mx, my
    SelectObject dcMem, vechi

    fisier = Curat(nume) & ".jpg"
    If GdipCreateBitmapFromHBITMAP(bmp, 0, imagine) = 0 Then
        If GdipSaveImageToFile(imagine, StrPtr(mDosar & "\" & fisier), mJpeg, 0) = 0 Then
            Salveaza = fisier
            mNr = mNr + 1
        End If
        GdipDisposeImage imagine
    End If

Final:
    If bmp <> 0 Then DeleteObject bmp
    If dcMem <> 0 Then DeleteDC dcMem
    If dcEcran <> 0 Then ReleaseDC 0, dcEcran
End Function

Public Function NrCapturi() As Long
    NrCapturi = mNr
End Function

' ---------------------------------------------------------------------
'  Arhiva: foile Inregistrare si Propunere ca text (cuFoileInregistrarii)
'  + tot ce e in dosar (si subdosarele), intr-un .zip.
'  Intoarce calea arhivei ("" daca Windows n-a putut-o face).
' ---------------------------------------------------------------------
Public Function Arhiveaza(ByVal dosar As String, Optional ByVal cuFoileInregistrarii As Boolean = True) As String
    Dim zip As String
    Dim f As Integer
    Dim sh As Object, tinta As Object, sursa As Object
    Dim t0 As Double
    Dim n As Long

    On Error GoTo Esec
    If Len(dosar) = 0 Or Len(Dir(dosar, vbDirectory)) = 0 Then Exit Function
    If cuFoileInregistrarii Then
        ExportaFoaie Inregistrare.FOAIE_INREG, dosar & "\inregistrare.txt"
        ExportaFoaie Interpretor.FOAIE_PROPUNERE, dosar & "\propunere.txt"
    End If

    zip = dosar & ".zip"
    If Len(Dir(zip)) > 0 Then Kill zip
    ' arhiva goala, apoi Windows (Explorer) copiaza fisierele in ea
    f = FreeFile
    Open zip For Output As #f
    Print #f, "PK" & Chr$(5) & Chr$(6) & String$(18, vbNullChar);
    Close #f

    Set sh = CreateObject("Shell.Application")
    Set tinta = sh.Namespace(CVar(zip))
    Set sursa = sh.Namespace(CVar(dosar))
    If tinta Is Nothing Or sursa Is Nothing Then Exit Function
    n = sursa.Items.Count
    tinta.CopyHere sursa.Items, 4 + 16 + 1024
    ' copierea merge in fundal: astept sa ajunga toate fisierele
    t0 = Cronometru()
    Do
        PompaMesaje
        Sleep 300
        If tinta.Items.Count >= n Then Exit Do
        If Cronometru() - t0 > 300 Then Exit Function
    Loop
    ' si sa se termine scrierea ultimului
    Do
        PompaMesaje
        Sleep 300
        If PotDeschide(zip) Then Exit Do
        If Cronometru() - t0 > 300 Then Exit Function
    Loop
    Arhiveaza = zip
    Exit Function
Esec:
    Arhiveaza = ""
End Function

' Un text in fisier (UTF-8), de ex. raportul rularii cu poze.
Public Sub ScrieText(ByVal cale As String, ByVal text As String)
    Dim st As Object

    On Error Resume Next
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile cale, 2
    st.Close
End Sub

' O foaie ca text cu tab-uri: randul de cap (randCap) si randurile de la primulRand
' pana la ultimul completat (de ex. doar Log-ul unei rulari). primulRand <= randCap = toata foaia.
Public Sub ExportaFoaieDeLa(ByVal numeFoaie As String, ByVal cale As String, ByVal randCap As Long, ByVal primulRand As Long)
    On Error Resume Next
    ExportaRanduri numeFoaie, cale, randCap, primulRand
End Sub

' Deschide Explorer cu fisierul selectat (ca sa-l tragi in conversatie).
Public Sub ArataInExplorer(ByVal cale As String)
    On Error Resume Next
    Shell "explorer.exe /select,""" & cale & """", vbNormalFocus
End Sub

' ---------------------------------------------------------------------
'  Cutia neagra (v4.02): capturi tinute in memorie, salvate doar la oprire
' ---------------------------------------------------------------------
' Zona ferestrei h (si a ferestrei de sub ea, daca h e un popup), taiata la ecran. False = nimic de capturat.
Public Function ZonaFereastra(ByVal h As LongPtr, ByRef x0 As Long, ByRef y0 As Long, ByRef x1 As Long, ByRef y1 As Long) As Boolean
    Dim r As RECTAPI, rf As RECTAPI
    Dim hSub As LongPtr

    On Error GoTo Gata
    If h = 0 Then Exit Function
    If GetWindowRect(h, r) = 0 Then Exit Function
    x0 = r.Left: y0 = r.Top: x1 = r.Right: y1 = r.Bottom
    hSub = FereastraDeSub(h)
    If hSub <> 0 Then
        If GetWindowRect(hSub, rf) <> 0 Then
            If rf.Left < x0 Then x0 = rf.Left
            If rf.Top < y0 Then y0 = rf.Top
            If rf.Right > x1 Then x1 = rf.Right
            If rf.Bottom > y1 Then y1 = rf.Bottom
        End If
    End If
    LimiteazaLaEcran x0, y0, x1, y1
    ZonaFereastra = (x1 > x0 And y1 > y0)
Gata:
End Function

' Marimea ecranului (toate monitoarele): cea mai mare captura posibila.
Public Sub MarimeEcran(ByRef latime As Long, ByRef inaltime As Long)
    On Error Resume Next
    latime = GetSystemMetrics(SM_CXVIRTUALSCREEN)
    inaltime = GetSystemMetrics(SM_CYVIRTUALSCREEN)
End Sub

' Copia ecranului din zona data, in bitmap-ul hbm (16 biti pe pixel, in memoria Excel), fara sa salveze nimic.
' Refoloseste hbm cand are aceeasi marime; altfel il sterge si face altul. False = nu a mers.
Public Function CopiazaZona(ByVal x0 As Long, ByVal y0 As Long, ByVal latime As Long, ByVal inaltime As Long, _
                            ByRef hbm As LongPtr, ByRef latBmp As Long, ByRef inaltBmp As Long) As Boolean
    Dim bi As BITMAPINFOHEADER
    Dim biti As LongPtr
    Dim dcEcran As LongPtr, dcMem As LongPtr, vechi As LongPtr

    On Error GoTo Final
    If latime <= 0 Or inaltime <= 0 Then Exit Function
    If hbm <> 0 And (latBmp <> latime Or inaltBmp <> inaltime) Then
        DeleteObject hbm
        hbm = 0
    End If
    dcEcran = GetDC(0)
    If dcEcran = 0 Then Exit Function
    If hbm = 0 Then
        bi.biSize = LenB(bi)
        bi.biWidth = latime
        bi.biHeight = inaltime
        bi.biPlanes = 1
        bi.biBitCount = BITI_CUTIE
        bi.biCompression = BI_RGB
        hbm = CreateDIBSection(dcEcran, bi, DIB_RGB_COLORS, biti, 0, 0)
        If hbm = 0 Then GoTo Final
        latBmp = latime
        inaltBmp = inaltime
    End If
    dcMem = CreateCompatibleDC(dcEcran)
    If dcMem = 0 Then GoTo Final
    vechi = SelectObject(dcMem, hbm)
    ' fara CAPTUREBLT: popup-urile SAP sunt ferestre obisnuite, iar CAPTUREBLT poate face sageata mouse-ului sa clipeasca
    CopiazaZona = (BitBlt(dcMem, 0, 0, latime, inaltime, dcEcran, x0, y0, SRCCOPY) <> 0)
    SelectObject dcMem, vechi
Final:
    If dcMem <> 0 Then DeleteDC dcMem
    If dcEcran <> 0 Then ReleaseDC 0, dcEcran
End Function

' Bitmap-ul hbm (nefolosit de vreun DC) ca JPEG in cale; GDI+ pornit doar pentru el. False = nu a mers.
Public Function SalveazaBitmapJpeg(ByVal hbm As LongPtr, ByVal cale As String) As Boolean
    Dim intrare As GDIPLUSINTRARE
    Dim codec As GUIDAPI
    Dim jeton As LongPtr, imagine As LongPtr

    On Error GoTo Final
    If hbm = 0 Then Exit Function
    intrare.GdiplusVersion = 1
    If GdiplusStartup(jeton, intrare, 0) <> 0 Then Exit Function
    If CLSIDFromString(StrPtr(CODEC_JPEG), codec) = 0 Then
        If GdipCreateBitmapFromHBITMAP(hbm, 0, imagine) = 0 Then
            SalveazaBitmapJpeg = (GdipSaveImageToFile(imagine, StrPtr(cale), codec, 0) = 0)
            GdipDisposeImage imagine
        End If
    End If
Final:
    If jeton <> 0 Then GdiplusShutdown jeton
End Function

' Dosarul (si cei de deasupra), daca lipseste.
Public Sub AsiguraDosar(ByVal cale As String)
    On Error Resume Next
    CreeazaDosar cale
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' Cerc rosu cu cruce in punctul (x, y): locul click-ului.
Private Sub Marcheaza(ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long)
    Dim creion As LongPtr, vechiCreion As LongPtr, vechiFundal As LongPtr

    creion = CreatePen(PS_SOLID, 3, RGB(230, 30, 30))
    If creion = 0 Then Exit Sub
    vechiCreion = SelectObject(dc, creion)
    vechiFundal = SelectObject(dc, GetStockObject(NULL_BRUSH))
    Ellipse dc, x - 14, y - 14, x + 15, y + 15
    MoveToEx dc, x - 24, y, 0
    LineTo dc, x - 7, y
    MoveToEx dc, x + 8, y, 0
    LineTo dc, x + 25, y
    MoveToEx dc, x, y - 24, 0
    LineTo dc, x, y - 7
    MoveToEx dc, x, y + 8, 0
    LineTo dc, x, y + 25
    SelectObject dc, vechiFundal
    SelectObject dc, vechiCreion
    DeleteObject creion
End Sub

Private Sub ExportaFoaie(ByVal numeFoaie As String, ByVal cale As String)
    ExportaRanduri numeFoaie, cale, 0, 1
End Sub

Private Sub ExportaRanduri(ByVal numeFoaie As String, ByVal cale As String, ByVal randCap As Long, ByVal primulRand As Long)
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long, c As Long, ultim As Long, ultimaCol As Long
    Dim linie As String, text As String
    Dim gasit As Range

    Set ws = Foi.FoaieDupaNume(numeFoaie)
    If ws Is Nothing Then Exit Sub
    Set gasit = ws.Cells.Find("*", , xlValues, , xlByRows, xlPrevious)
    If gasit Is Nothing Then Exit Sub
    ultim = gasit.Row
    Set gasit = ws.Cells.Find("*", , xlValues, , xlByColumns, xlPrevious)
    If gasit Is Nothing Then Exit Sub
    ultimaCol = gasit.Column
    If primulRand <= randCap Or primulRand < 1 Then primulRand = 1
    If primulRand > ultim Then primulRand = ultim
    v = ws.Range(ws.Cells(1, 1), ws.Cells(ultim, ultimaCol)).Value
    For r = 1 To UBound(v, 1)
        If r = randCap Or r >= primulRand Then
            linie = ""
            For c = 1 To UBound(v, 2)
                If c > 1 Then linie = linie & vbTab
                If Not IsError(v(r, c)) Then linie = linie & Replace(Replace(CStr(v(r, c)), vbCr, " "), vbLf, " ")
            Next c
            text = text & linie & vbCrLf
        End If
    Next r
    ScrieText cale, text
End Sub

' Fereastra de sub un popup: proprietarul lui, cel de sus (vizibil, nu minimizat). 0 = nu are.
Private Function FereastraDeSub(ByVal h As LongPtr) As LongPtr
    Dim o As LongPtr, urm As LongPtr
    Dim i As Long

    o = GetWindow(h, GW_OWNER)
    If o = 0 Then Exit Function
    For i = 1 To 5
        urm = GetWindow(o, GW_OWNER)
        If urm = 0 Then Exit For
        o = urm
    Next i
    If IsWindowVisible(o) = 0 Or IsIconic(o) <> 0 Then Exit Function
    FereastraDeSub = o
End Function

' Dreptunghiul, taiat la marginile ecranului (toate monitoarele).
Private Sub LimiteazaLaEcran(ByRef x0 As Long, ByRef y0 As Long, ByRef x1 As Long, ByRef y1 As Long)
    Dim vx As Long, vy As Long, vw As Long, vh As Long

    vx = GetSystemMetrics(SM_XVIRTUALSCREEN)
    vy = GetSystemMetrics(SM_YVIRTUALSCREEN)
    vw = GetSystemMetrics(SM_CXVIRTUALSCREEN)
    vh = GetSystemMetrics(SM_CYVIRTUALSCREEN)
    If vw <= 0 Or vh <= 0 Then Exit Sub
    If x0 < vx Then x0 = vx
    If y0 < vy Then y0 = vy
    If x1 > vx + vw Then x1 = vx + vw
    If y1 > vy + vh Then y1 = vy + vh
End Sub

Private Function PotDeschide(ByVal cale As String) As Boolean
    Dim f As Integer

    On Error GoTo Nu
    f = FreeFile
    Open cale For Binary Access Read Lock Read Write As #f
    Close #f
    PotDeschide = True
    Exit Function
Nu:
    PotDeschide = False
End Function

Private Sub CreeazaDosar(ByVal cale As String)
    Dim parti() As String
    Dim i As Long
    Dim acum As String

    parti = Split(cale, "\")
    acum = parti(0)
    For i = 1 To UBound(parti)
        acum = acum & "\" & parti(i)
        If Len(parti(i)) > 0 Then
            If Len(Dir(acum, vbDirectory)) = 0 Then MkDir acum
        End If
    Next i
End Sub

' Fara caracterele interzise in numele de fisier.
Private Function Curat(ByVal s As String) As String
    Dim i As Long
    Dim ch As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Then ch = "_"
        Curat = Curat & ch
    Next i
End Function
