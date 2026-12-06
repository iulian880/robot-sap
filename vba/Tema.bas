Attribute VB_Name = "Tema"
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
'  Tema - culori, font, banner, capete de tabel si butoane.
'  Un singur loc pentru aspect: daca vrei alta culoare sau alt font,
'  o schimbi aici (si in tools/build_v3.py, care pregateste fisierul
'  fara Excel, ca sa arate bine si cu macro-urile oprite).
' =====================================================================

Public Const FONT_UI As String = "Segoe UI"

' Culori (RGB ca numar: R + G*256 + B*65536)
Public Const CUL_NAVY As Long = 4467231             ' 31, 42, 68
Public Const CUL_ACCENT As Long = 15560495          ' 47, 111, 237
Public Const CUL_ACCENT_DESCHIS As Long = 16707816  ' 232, 240, 254
Public Const CUL_GRI As Long = 15591138             ' 226, 230, 237
Public Const CUL_TEXT As Long = 3615007             ' 31, 41, 55
Public Const CUL_VERDE As Long = 5938718            ' 30, 158, 90
Public Const CUL_ROSU As Long = 4539862             ' 214, 69, 69
Public Const CUL_AMBRA As Long = 423897             ' 217, 119, 6
Public Const CUL_ALB As Long = 16777215
Public Const CUL_VERDE_TEXT As Long = 3433750       ' 22, 101, 52
Public Const CUL_ROSU_TEXT As Long = 1776537        ' 153, 27, 27
Public Const CUL_AMBRA_TEXT As Long = 934034        ' 146, 64, 14
Public Const CUL_ALBASTRU_TEXT As Long = 14175773   ' 29, 78, 216
Public Const CUL_SLATE As Long = 6903111            ' 71, 85, 105
Public Const CUL_CARD As Long = 16447478            ' 246, 247, 250
Public Const CUL_TEXT_ESTOMPAT As Long = 11510684   ' 156, 163, 175 (butoane indisponibile)

' Fundaluri deschise pentru randuri (formatare conditionala)
Public Const CUL_FUNDAL_GRI As Long = 16184563      ' 243, 244, 246
Public Const CUL_FUNDAL_ALBASTRU As Long = 16774895 ' 239, 246, 255
Public Const CUL_FUNDAL_VERDE As Long = 15990252    ' 236, 253, 243
Public Const CUL_FUNDAL_ROSU As Long = 15921918     ' 254, 242, 242
Public Const CUL_FUNDAL_AMBRA As Long = 13104126    ' 254, 243, 199

' Panoul "Pupitru" (v3.42, intunecat): culorile din spec 6.3, RGB in comentariu
Public Const PP_FUNDAL As Long = 1446158      ' 14, 17, 22  fundal foaie
Public Const PP_CARD As Long = 2235158        ' 22, 27, 34  carduri
Public Const PP_CAMP As Long = 3155487        ' 31, 38, 48  comutator / camp (fundal)
Public Const PP_LINIE As Long = 4010538       ' 42, 50, 61  linii, contururi
Public Const PP_BARA As Long = 3810072        ' 24, 35, 58  bara de sus
Public Const PP_TEXT As Long = 15788774       ' 230, 234, 240  text principal
Public Const PP_TEXT2 As Long = 12299683      ' 163, 173, 187  text secundar
Public Const PP_ESTOMPAT As Long = 8746603    ' 107, 118, 133  text estompat
Public Const PP_ACCENT As Long = 16747852     ' 76, 141, 255  ales / in lucru
Public Const PP_ALES_FUNDAL As Long = 5058076 ' 28, 46, 77  ales: fundal
Public Const PP_ALES_TEXT As Long = 16760989  ' 157, 192, 255  ales: text
Public Const PP_TEST As Long = 3573283        ' 35, 134, 54  Test, Gata (buton)
Public Const PP_GATA_TEXT As Long = 6607702   ' 86, 211, 100  Gata (text)
Public Const PP_REAL As Long = 894706         ' 242, 166, 13  Real (buton)
Public Const PP_REAL_PE As Long = 4891        ' 27, 19, 0  text pe butonul Real
Public Const PP_REAL_FUNDAL As Long = 1057582 ' 46, 35, 16  Real: fundal
Public Const PP_REAL_TEXT As Long = 4372981   ' 245, 185, 66  Real: text
Public Const PP_STOP As Long = 3356378        ' 218, 54, 51  OPRESTE, eroare
Public Const PP_EROARE_TEXT As Long = 7502847 ' 255, 123, 114  eroare (text)
Public Const PP_EROARE_FUNDAL As Long = 1513261 ' 45, 23, 23  eroare (fundal)

' Bara de butoane din capul foilor Config, Pasi, Log, Rezultate
Public Const BARA_RAND As Long = 4
Public Const BARA_INALTIME As Single = 24
Public Const BARA_STANGA As Single = 6
Public Const BARA_PAS As Single = 8

' Simbol Unicode + spatiu (simbolurile nu se scriu direct in cod,
' ca sa nu depinda de code page).
Public Function Sym(ByVal cod As Long) As String
    Sym = ChrW$(cod) & " "
End Function

' ---------------------------------------------------------------------
'  Banner: randurile 1-2 (titlu + explicatie), randul 4 = bara de butoane.
' ---------------------------------------------------------------------
Public Sub Banner(ByVal ws As Worksheet, ByVal ultimaCol As Long, ByVal titlu As String, ByVal subtitlu As String)
    With ws.Range(ws.Cells(1, 1), ws.Cells(2, ultimaCol))
        .Interior.Color = CUL_NAVY
        .Font.Name = FONT_UI
        .Font.Color = CUL_ALB
    End With
    ws.Rows(1).RowHeight = 34
    ws.Rows(2).RowHeight = 20
    ws.Rows(3).RowHeight = 6
    ws.Rows(4).RowHeight = 30
    ws.Rows(5).RowHeight = 6

    With ws.Cells(1, 1)
        .Value = titlu
        .Font.Size = 18
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlBottom
        .IndentLevel = 1
    End With
    With ws.Cells(2, 1)
        .Value = subtitlu
        .Font.Size = 9
        .Font.Bold = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
End Sub

Public Sub CapTabel(ByVal zona As Range)
    With zona
        .Interior.Color = CUL_NAVY
        .Font.Name = FONT_UI
        .Font.Color = CUL_ALB
        .Font.Bold = True
        .Font.Size = 10
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 0
    End With
    zona.Rows(1).EntireRow.RowHeight = 24
End Sub

' Fereastra foii: fara linii de grila, cu randurile de sus inghetate.
Public Sub AspectFereastra(ByVal ws As Worksheet, ByVal randuriInghetate As Long, ByVal coloaneInghetate As Long)
    Dim activa As Object

    On Error Resume Next
    Set activa = ActiveSheet
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .DisplayGridlines = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = coloaneInghetate
        .SplitRow = randuriInghetate
        If randuriInghetate > 0 Or coloaneInghetate > 0 Then .FreezePanes = True
    End With
    If Not activa Is Nothing Then activa.Activate
End Sub

' ---------------------------------------------------------------------
'  Validari si formatare conditionala, independente de limba Excel.
' ---------------------------------------------------------------------
Public Sub ValidareLista(ByVal zona As Range, ByVal valori As String, Optional ByVal mesaj As String = "")
    On Error Resume Next
    zona.Validation.Delete
    zona.Validation.Add Type:=3, AlertStyle:=1, Operator:=1, Formula1:=valori   ' xlValidateList
    zona.Validation.IgnoreBlank = True
    zona.Validation.InCellDropdown = True
    If Len(mesaj) > 0 Then
        zona.Validation.InputMessage = Left$(mesaj, 255)
        zona.Validation.ShowInput = True
    End If
End Sub

Public Sub ValidareNumar(ByVal zona As Range, Optional ByVal mesaj As String = "")
    On Error Resume Next
    zona.Validation.Delete
    zona.Validation.Add Type:=1, AlertStyle:=1, Operator:=7, Formula1:="0"   ' numar intreg >= 0
    zona.Validation.IgnoreBlank = True
    zona.Validation.ErrorMessage = "Aici se scrie un numar intreg (0 sau mai mare)."
    If Len(mesaj) > 0 Then
        zona.Validation.InputMessage = Left$(mesaj, 255)
        zona.Validation.ShowInput = True
    End If
End Sub

' Regula de formatare conditionala. Formula se scrie in engleza (cu
' virgula) si relativ la prima celula din zona; o traduc in limba
' Excel-ului local, ca sa mearga si pe un Excel in romana.
'   fundal / culText = -1 inseamna "nu schimba".
Public Function RegulaCF(ByVal zona As Range, ByVal formulaEn As String, ByVal fundal As Long, _
                    ByVal culText As Long, Optional ByVal gros As Boolean = False, _
                    Optional ByVal taiat As Boolean = False, Optional ByVal opreste As Boolean = False) As Object
    Dim ws As Worksheet
    Dim tmp As Range
    Dim formulaLocala As String
    Dim fc As Object
    Dim activa As Object

    Set ws = zona.Worksheet
    Set tmp = ws.Cells(1, ws.Columns.Count)
    tmp.Formula = formulaEn
    formulaLocala = tmp.FormulaLocal
    tmp.Clear

    ' formula relativa se interpreteaza fata de celula activa
    Set activa = ActiveSheet
    ws.Activate
    zona.Cells(1, 1).Select
    Set fc = zona.FormatConditions.Add(Type:=2, Formula1:=formulaLocala)   ' xlExpression
    If fundal >= 0 Then fc.Interior.Color = fundal
    If culText >= 0 Then fc.Font.Color = culText
    If gros Then fc.Font.Bold = True
    If taiat Then fc.Font.Strikethrough = True
    fc.StopIfTrue = opreste
    If Not activa Is Nothing Then activa.Activate
    Set RegulaCF = fc
End Function

' ---------------------------------------------------------------------
'  Butoane = forme rotunjite colorate.
'  Intoarce True daca butonul a fost creat acum; daca exista deja, ii
'  reface doar textul, culorile si macro-ul (pozitia o lasa in pace).
' ---------------------------------------------------------------------
Public Function Buton(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal macro As String, _
                      ByVal stanga As Single, ByVal sus As Single, ByVal latime As Single, ByVal inaltime As Single, _
                      ByVal culoare As Long, ByVal culoareText As Long, ByVal marime As Single) As Boolean
    Dim s As Shape

    On Error Resume Next
    Set s = ws.Shapes(nume)
    On Error GoTo 0

    If s Is Nothing Then
        Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, stanga, sus, latime, inaltime)
        s.Name = nume
        Buton = True
    End If
    StilButon s, text, macro, culoare, culoareText, marime
End Function

' Buton care umple o zona de celule (cu 3 puncte margine).
Public Function ButonInZona(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal macro As String, _
                            ByVal zona As Range, ByVal culoare As Long, ByVal culoareText As Long, ByVal marime As Single) As Boolean
    ButonInZona = Buton(ws, nume, text, macro, zona.Left + 3, zona.Top + 3, zona.Width - 6, zona.Height - 6, _
                        culoare, culoareText, marime)
End Function

' Butonul cu numarul "index" (0, 1, 2...) din bara de sus a unei foi.
Public Function ButonBara(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal macro As String, _
                          ByVal index As Long, ByVal latime As Single, ByVal culoare As Long, ByVal culoareText As Long) As Boolean
    Dim sus As Single

    sus = ws.Rows(BARA_RAND).Top + (ws.Rows(BARA_RAND).Height - BARA_INALTIME) / 2
    ButonBara = Buton(ws, nume, text, macro, BARA_STANGA + index * (latime + BARA_PAS), sus, latime, BARA_INALTIME, _
                      culoare, culoareText, 9)
End Function

Public Sub StilButon(ByVal s As Shape, ByVal text As String, ByVal macro As String, _
                     ByVal culoare As Long, ByVal culoareText As Long, ByVal marime As Single)
    With s
        .Adjustments(1) = 0.2
        .Line.Visible = msoFalse
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = culoare
        .Fill.Transparency = 0
        .Shadow.Visible = msoFalse
        .Placement = xlFreeFloating
        .OnAction = "'" & ThisWorkbook.Name & "'!" & macro
        With .TextFrame2
            .WordWrap = msoTrue
            .AutoSize = msoAutoSizeNone
            .MarginLeft = 4
            .MarginRight = 4
            .MarginTop = 2
            .MarginBottom = 2
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.Text = text
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            With .TextRange.Font
                .Name = FONT_UI
                .Size = marime
                .Bold = msoTrue
                .Fill.ForeColor.RGB = culoareText
            End With
        End With
    End With
End Sub

' Comutator: aprins (culoare plina, text alb) sau stins (gri, text inchis).
Public Sub Comutator(ByVal ws As Worksheet, ByVal nume As String, ByVal aprins As Boolean, ByVal culoare As Long)
    Dim s As Shape

    On Error Resume Next
    Set s = ws.Shapes(nume)
    On Error GoTo 0
    If s Is Nothing Then Exit Sub

    If aprins Then
        s.Fill.ForeColor.RGB = culoare
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = CUL_ALB
    Else
        s.Fill.ForeColor.RGB = CUL_GRI
        s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = CUL_TEXT
    End If
End Sub

' Culorile unui buton (fundal + text), fara alta schimbare.
Public Sub Culori(ByVal ws As Worksheet, ByVal nume As String, ByVal fundal As Long, ByVal culText As Long)
    Dim s As Shape

    On Error Resume Next
    Set s = ws.Shapes(nume)
    On Error GoTo 0
    If s Is Nothing Then Exit Sub
    s.Fill.ForeColor.RGB = fundal
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = culText
End Sub

' Optiune dintr-o pereche (de ex. Test / Real): aleasa = culoare plina + bifa; nealeasa = gri;
' indisponibila (nu se poate alege acum) = estompata, ca sa nu para doar nealeasa.
Public Sub Optiune(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal aleasa As Boolean, _
                   ByVal disponibila As Boolean, ByVal culoare As Long)
    If Not disponibila Then
        TextButon ws, nume, text
        Culori ws, nume, CUL_FUNDAL_GRI, CUL_TEXT_ESTOMPAT
    ElseIf aleasa Then
        TextButon ws, nume, Sym(10004) & text
        Culori ws, nume, culoare, CUL_ALB
    Else
        TextButon ws, nume, text
        Culori ws, nume, CUL_GRI, CUL_TEXT
    End If
End Sub

Public Sub TextButon(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String)
    On Error Resume Next
    ws.Shapes(nume).TextFrame2.TextRange.Text = text
End Sub

' Sterge formele ale caror nume incep cu prefixul dat ("" = toate),
' plus butoanele vechi, gri, de formular.
Public Sub StergeForme(ByVal ws As Worksheet, Optional ByVal prefix As String = "")
    Dim i As Long

    On Error Resume Next
    If Len(prefix) = 0 Then ws.Buttons.Delete
    For i = ws.Shapes.Count To 1 Step -1
        If Len(prefix) = 0 Or Left$(ws.Shapes(i).Name, Len(prefix)) = prefix Then ws.Shapes(i).Delete
    Next i
End Sub
