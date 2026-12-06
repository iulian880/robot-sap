Attribute VB_Name = "Pupitru"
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
'  Pupitru - Panoul "Pupitru" (v3.42): formele lui, asezarea lor dupa
'  PanouAranjare si textele / culorile dupa starea robotului.
'  Valorile afisate stau pe foaia ascunsa PanouDate (A = cheia,
'  B = valoarea); setarile raman in Config. Cat ruleaza robotul, Panoul
'  isi schimba doar textele, culorile si segmentele barei (RedaStare):
'  fara rearanjare, fara Activate / Select, fara dialoguri.
' =====================================================================

Public Const FOAIE_DATE As String = "PanouDate"

' Cheile din PanouDate
Public Const PD_STARE As String = "stare_cod"          ' pregatit | ruleaza | oprit | stoptest | gata
Public Const PD_DETALIU As String = "detaliu"
Public Const PD_ATENTIE As String = "atentie"
Public Const PD_ULTIMA As String = "ultima"
Public Const PD_COMENZI As String = "comenzi"
Public Const PD_FACTURI As String = "facturi"
Public Const PD_TICHET As String = "tichet"
Public Const PD_FISIER As String = "fisier"
Public Const PD_DOSAR As String = "dosar"
Public Const PD_MODIFICAT As String = "modificat"
Public Const PD_MARIME As String = "marime"
Public Const PD_STARE_FISIER As String = "stare_fisier"
Public Const PD_PAS As String = "pas"                    ' al catelea pas de rulat e in lucru
Public Const PD_TOTAL As String = "total"                ' cati pasi are rularea
Public Const PD_BLOCURI_PASI As String = "blocuri_pasi"  ' blocul fiecarui pas de rulat, unite cu vbLf
Public Const PD_START As String = "start"
Public Const PD_DURATA As String = "durata"              ' secundele rularii terminate
Public Const PD_PAS_OPRIT As String = "pas_oprit"        ' numarul pasului la care s-a oprit (Continua)
Public Const PD_CFG As String = "cfg"                    ' strans | deschis
Public Const PD_PAS5 As String = "pas5"                  ' 1 = rulare "Pasi la 5 s"
Public Const PD_PAUZA As String = "pauza"
Public Const PD_SABLON As String = "sablon"              ' 1 = butonul "Sablon fisier"
Public Const PD_LISTA_RAMASA As String = "lista_ramasa"  ' v3.77: tichetele ramase dupa oprirea unei liste (Continua lista)
Public Const PD_TICHET_OPRIT As String = "tichet_oprit"  ' v3.77: tichetul la care s-a oprit lista
Public Const PD_RAPORT_LISTA As String = "raport_lista"  ' v3.79 (N7): calea fisierului cu raportul ultimei liste

Private Const MARKER As String = "pupitru-6"
Private Const CEL_MARKER As String = "H1"
Private Const MENIU As String = "RobotSAP_Meniu"
Private Const RAZA As Single = 6
Private Const TOLERANTA As Long = 4
Private Const MAX_DATE As Long = 60
Private Const MAX_SEG As Long = 10
Private Const TEXT_COPYRIGHT As String = "(c) 2026 Iulian Petcu"

' Rolurile formelor
Private Const R_CARD As Long = 1
Private Const R_FASIE As Long = 2
Private Const R_PUNCT As Long = 3
Private Const R_PISTA As Long = 4
Private Const R_BUTON As Long = 5
Private Const R_OPTIUNE As Long = 6
Private Const R_LEGATURA As Long = 7
Private Const R_EVIDENT As Long = 8
Private Const R_TEXT As Long = 9

Private mUltW As Long
Private mUltH As Long
Private mUltOpt As String
Private mDeAranjat As Boolean       ' dupa Deseneaza: urmatoarea Aranjeaza asaza tot
Private mStareRedata As String      ' stare_cod la ultima Reda; RedaStare face Reda intreaga cand se schimba
Private mDate As Variant            ' A1:B(MAX_DATE) din PanouDate, citit la fiecare redare

' Contextul redarii (citit o data de Reda)
Private mReal As Boolean
Private mTichete As Boolean
Private mProfil As String
Private mBlocuri As Collection
Private mSarite As String

' =====================================================================
'  Datele Panoului (foaia PanouDate)
' =====================================================================
Public Function MarkerAranjare() As String
    MarkerAranjare = MARKER
End Function

' Panoul are formele Pupitrului (markerul din H1 si bara de sus); altfel trebuie desenat.
Public Function Desenat() As Boolean
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(Interfata.FOAIE_PANOU)
    If ws Is Nothing Then Exit Function
    If CStr(ws.Range(CEL_MARKER).Value) <> MARKER Then Exit Function
    Desenat = Not (PanouCuForme() Is Nothing)
End Function

' Forma se vede acum pe Panou (de ex. "Alte moduri": meniul de unelte adauga modurile cand nu se vede).
Public Function Vizibil(ByVal nume As String) As Boolean
    Dim ws As Worksheet

    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Function
    Vizibil = Not (F(ws, nume) Is Nothing)
End Function

Public Sub Seteaza(ByVal cheie As String, ByVal valoare As Variant)
    Dim ws As Worksheet
    Dim r As Long

    On Error GoTo Gata
    Set ws = FoaieDate(True)
    If ws Is Nothing Then Exit Sub
    r = RandCheie(ws, cheie, True)
    If r = 0 Then Exit Sub
    If VarType(valoare) = vbString Then
        ws.Cells(r, 2).Value = "'" & valoare      ' textul ramane text (de ex. "-..." sau "=...")
    Else
        ws.Cells(r, 2).Value = valoare
    End If
Gata:
End Sub

Public Function Valoare(ByVal cheie As String) As Variant
    Dim ws As Worksheet
    Dim r As Long

    Valoare = ""
    On Error GoTo Gata
    Set ws = FoaieDate(False)
    If ws Is Nothing Then Exit Function
    r = RandCheie(ws, cheie, False)
    If r > 0 Then
        If Not IsEmpty(ws.Cells(r, 2).Value) And Not IsError(ws.Cells(r, 2).Value) Then Valoare = ws.Cells(r, 2).Value
    End If
Gata:
End Function

' Foaia PanouDate (foarte ascunsa). Se creeaza doar in afara rularii (crearea unei foi o activeaza).
Private Function FoaieDate(ByVal creeaza As Boolean) As Worksheet
    Dim ws As Worksheet
    Dim activa As Object

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOAIE_DATE)
    If ws Is Nothing And creeaza And Not Flux.InRulare Then
        Set activa = ActiveSheet
        Set ws = Foi.FoaieSauNoua(FOAIE_DATE)
        ws.Visible = xlSheetVeryHidden
        If Not activa Is Nothing Then activa.Activate
    End If
    Set FoaieDate = ws
End Function

Private Function RandCheie(ByVal ws As Worksheet, ByVal cheie As String, ByVal adauga As Boolean) As Long
    Dim m As Variant
    Dim r As Long

    m = Application.Match(cheie, ws.Columns(1), 0)
    If Not IsError(m) Then
        RandCheie = CLng(m)
    ElseIf adauga Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If Len(CStr(ws.Cells(r, 1).Value)) > 0 Then r = r + 1
        ws.Cells(r, 1).Value = cheie
        RandCheie = r
    End If
End Function

Private Sub CitesteDate()
    Dim ws As Worksheet

    mDate = Empty
    On Error Resume Next
    Set ws = FoaieDate(False)
    If ws Is Nothing Then Exit Sub
    mDate = ws.Range("A1:B" & MAX_DATE).Value
End Sub

Private Function D(ByVal cheie As String) As Variant
    Dim r As Long

    D = ""
    If Not IsArray(mDate) Then Exit Function
    For r = 1 To UBound(mDate, 1)
        If Not IsError(mDate(r, 1)) Then
            If StrComp(CStr(mDate(r, 1)), cheie, vbTextCompare) = 0 Then
                If Not IsEmpty(mDate(r, 2)) And Not IsError(mDate(r, 2)) Then D = mDate(r, 2)
                Exit Function
            End If
        End If
    Next r
End Function

Private Function DS(ByVal cheie As String) As String
    DS = Trim$(CStr(D(cheie)))
End Function

Private Function DN(ByVal cheie As String) As Long
    On Error Resume Next
    DN = CLng(Val(CStr(D(cheie))))
End Function

Private Function StareCod() As String
    StareCod = LCase$(DS(PD_STARE))
    If Len(StareCod) = 0 Then StareCod = "pregatit"
End Function

' =====================================================================
'  Desenarea: toate formele, o data (la prima deschidere, la Refa panoul)
' =====================================================================
Public Sub Deseneaza()
    Dim ws As Worksheet
    Dim lista As Variant
    Dim i As Long, nrErr As Long
    Dim nume As String, descr As String
    Dim ecran As Boolean, ev As Boolean

    If Flux.InRulare Then Exit Sub
    ecran = Application.ScreenUpdating
    ev = Application.EnableEvents
    On Error GoTo Eroare
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    FoaieDate True
    Set ws = Foi.FoaieSauNoua(Interfata.FOAIE_PANOU, 1)
    Tema.StergeForme ws
    ws.ScrollArea = ""
    On Error Resume Next
    ws.Cells.UnMerge
    ws.Cells.Validation.Delete
    On Error GoTo Eroare
    ws.Cells.Clear
    ws.Cells.Interior.Color = PP_FUNDAL
    ws.Cells.Font.Color = PP_FUNDAL
    ws.Cells.Font.Name = FONT_UI

    ' containerele primele (raman dedesubt), apoi restul in ordinea listei
    lista = Split(PanouAranjare.NumeElemente(), vbLf)
    For i = LBound(lista) To UBound(lista)
        nume = CStr(lista(i))
        If Rol(nume) = R_CARD Or Rol(nume) = R_FASIE Then CreeazaForma ws, nume
    Next i
    For i = LBound(lista) To UBound(lista)
        nume = CStr(lista(i))
        If Rol(nume) <> R_CARD And Rol(nume) <> R_FASIE Then
            CreeazaForma ws, nume
            ' umplerea segmentului sta deasupra lui
            If nume Like "pp_seg_#*" Then CreeazaForma ws, Replace(nume, "pp_seg_", "pp_umplere_")
        End If
    Next i
    ws.Range(CEL_MARKER).Value = MARKER
    AspectPanou ws

    mDeAranjat = True
    mStareRedata = ""
    Application.EnableEvents = ev
    Application.ScreenUpdating = ecran
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.EnableEvents = ev
    Application.ScreenUpdating = ecran
    Err.Raise nrErr, "Pupitru.Deseneaza", descr
End Sub

' Fereastra Panoului: fara grila si capete, zoom 100%, sus-stanga.
Private Sub AspectPanou(ByVal ws As Worksheet)
    Dim activa As Object

    On Error Resume Next
    Set activa = ActiveSheet
    If Not activa Is ws Then ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .DisplayGridlines = False
        .DisplayHeadings = False
        .Zoom = 100
        .ScrollRow = 1
        .ScrollColumn = 1
    End With
    If Not activa Is Nothing Then
        If Not activa Is ws Then activa.Activate
    End If
End Sub

Private Sub CreeazaForma(ByVal ws As Worksheet, ByVal nume As String)
    Dim s As Shape
    Dim r As Long

    r = Rol(nume)
    Select Case r
        Case R_PUNCT
            Set s = ws.Shapes.AddShape(msoShapeOval, 0, 0, 8, 8)
        Case R_FASIE, R_TEXT, R_LEGATURA
            Set s = ws.Shapes.AddShape(msoShapeRectangle, 0, 0, 40, 12)
        Case Else
            Set s = ws.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 40, 12)
    End Select
    s.Name = nume
    s.Placement = xlFreeFloating
    s.LockAspectRatio = msoFalse
    s.Shadow.Visible = msoFalse
    s.Line.Visible = msoFalse
    s.Fill.Visible = msoFalse

    Select Case r
        Case R_CARD
            Umple s, PP_CARD
            s.Line.Visible = msoTrue
            s.Line.ForeColor.RGB = PP_LINIE
            s.Line.Weight = 0.75
        Case R_FASIE
            Umple s, IIf(nume = "pp_linie_real", PP_REAL, PP_BARA)
        Case R_PUNCT
            Umple s, PP_ESTOMPAT
        Case R_PISTA
            Umple s, IIf(nume Like "pp_umplere_*", PP_ACCENT, PP_CAMP)
        Case R_BUTON, R_OPTIUNE
            Umple s, PP_CAMP
        Case R_EVIDENT
            Umple s, PP_REAL_FUNDAL
    End Select

    If r <> R_CARD And r <> R_FASIE And r <> R_PUNCT And r <> R_PISTA Then
        With s.TextFrame2
            .WordWrap = msoFalse
            .AutoSize = msoAutoSizeNone
            .MarginTop = 0
            .MarginBottom = 0
            If r = R_BUTON Or r = R_OPTIUNE Then
                .MarginLeft = 2
                .MarginRight = 2
            ElseIf r = R_EVIDENT Then
                .MarginLeft = 6
                .MarginRight = 4
            Else
                .MarginLeft = 0
                .MarginRight = 0
            End If
            If nume Like "pp_recent_col_*" Then
                .VerticalAnchor = msoAnchorTop
            Else
                .VerticalAnchor = msoAnchorMiddle
            End If
            .TextRange.Text = " "                 ' niciodata gol: un text gol isi pierde formatul
            .TextRange.ParagraphFormat.Alignment = Aliniere(nume, r)
            With .TextRange.Font
                .Name = FONT_UI
                .Size = 9
                .Bold = IIf(EsteBold(nume, r), msoTrue, msoFalse)
                .Fill.ForeColor.RGB = PP_TEXT
            End With
        End With
    End If
    s.Visible = msoFalse
End Sub

Private Sub Umple(ByVal s As Shape, ByVal culoare As Long)
    s.Fill.Visible = msoTrue
    s.Fill.Solid
    s.Fill.ForeColor.RGB = culoare
    s.Fill.Transparency = 0
End Sub

Private Function Rol(ByVal nume As String) As Long
    Select Case nume
        Case "pp_stare_card", "pp_cfg_card", "pp_rezumat", "pp_recent_card", "pp_banda"
            Rol = R_CARD
        Case "pp_bara", "pp_linie_real"
            Rol = R_FASIE
        Case "pp_stare_punct"
            Rol = R_PUNCT
        Case "pp_porneste", "pp_opreste", "pp_continua", "pp_fis_alege", "pp_fis_reimprospateaza", "pp_fis_sablon", _
             "pp_continua_lista", "pp_sentry"
            Rol = R_BUTON
        Case "pp_sistem", "pp_mod", "pp_tab_config", "pp_tab_pasi", "pp_tab_log", "pp_tab_rezultate", "pp_foi", _
             "pp_concentrare", "pp_unelte", "pp_sursa_tichete", "pp_sursa_fisiere", "pp_fis_auto", "pp_fis_manual", _
             "pp_tic_primul", "pp_tic_toate", "pp_tic_ales", "pp_mod_test", "pp_mod_real"
            Rol = R_OPTIUNE
        Case "pp_continua_alt", "pp_moduri", "pp_cfg_restrange", "pp_inapoi", "pp_modifica", "pp_sys_nou", _
             "pp_fis_downloads", "pp_oprire"
            Rol = R_LEGATURA
        Case "pp_atentie", "pp_avert_real"
            Rol = R_EVIDENT
        Case Else
            If nume Like "pp_seg_#*" Or nume Like "pp_umplere_#*" Then
                Rol = R_PISTA
            ElseIf nume Like "pp_sys_#*" Or nume Like "pp_blk_#*" Then
                Rol = R_OPTIUNE
            Else
                Rol = R_TEXT
            End If
    End Select
End Function

Private Function Aliniere(ByVal nume As String, ByVal r As Long) As Long
    Select Case nume
        Case "pp_stare_timp", "pp_copyright", "pp_cfg_blocata", "pp_cfg_restrange", "pp_modifica", "pp_moduri", _
             "pp_continua_alt"
            Aliniere = msoAlignRight
        Case Else
            If r = R_BUTON Or r = R_OPTIUNE Or nume Like "pp_seg_et_*" Then
                Aliniere = msoAlignCenter
            Else
                Aliniere = msoAlignLeft
            End If
    End Select
End Function

Private Function EsteBold(ByVal nume As String, ByVal r As Long) As Boolean
    Select Case nume
        Case "pp_titlu", "pp_stare_cuvant", "pp_cfg_titlu", "pp_cifre_titlu", "pp_comenzi_et", "pp_facturi_et", _
             "pp_tichet_et", "pp_recent_titlu", "pp_comenzi", "pp_facturi", "pp_tichet", "pp_cfg_blocata"
            EsteBold = True
        Case Else
            EsteBold = (r = R_BUTON Or r = R_OPTIUNE Or r = R_LEGATURA)
    End Select
End Function

' Macro-ul formelor clicabile ("" = nu e clicabila).
Private Function Macro(ByVal nume As String) As String
    Select Case nume
        Case "pp_tab_config"
            Macro = "Interfata.ArataConfig"
        Case "pp_tab_pasi"
            Macro = "Interfata.ArataPasi"
        Case "pp_tab_log"
            Macro = "Interfata.ArataLog"
        Case "pp_tab_rezultate"
            Macro = "Interfata.ArataRezultate"
        Case "pp_foi"
            Macro = "Interfata.MeniuFoi"
        Case "pp_concentrare"
            Macro = "Interfata.ComutaConcentrare"
        Case "pp_unelte"
            Macro = "Interfata.MeniuUnelte"
        Case "pp_porneste"
            Macro = "Interfata.PornesteRobot"
        Case "pp_opreste"
            Macro = "Interfata.OpresteRobot"
        Case "pp_continua"
            Macro = "Interfata.ContinuaDeLaPas"
        Case "pp_continua_alt"
            Macro = "Interfata.ContinuaDeLaAltPas"
        Case "pp_continua_lista"
            Macro = "Interfata.ContinuaListaTichete"
        Case "pp_sentry"
            Macro = "Sentry.Meniu"                  ' v3.81: porneste / opreste si listele urmarite
        Case "pp_moduri"
            Macro = "Interfata.MeniuModuri"
        Case "pp_cfg_restrange", "pp_modifica", "pp_inapoi"
            Macro = "Interfata.ComutaConfigurare"
        Case "pp_sys_nou"
            Macro = "Interfata.ProfilNou"
        Case "pp_sursa_tichete"
            Macro = "Interfata.ModTichete"
        Case "pp_sursa_fisiere"
            Macro = "Interfata.ModFisiere"
        Case "pp_tic_primul"
            Macro = "Interfata.TichetPrimul"
        Case "pp_tic_toate"
            Macro = "Interfata.ComutaToateTicheteleOpen"
        Case "pp_tic_ales"
            Macro = "Interfata.CereTichetAles"
        Case "pp_fis_auto"
            Macro = "Interfata.SursaAuto"
        Case "pp_fis_manual"
            Macro = "Interfata.SursaManual"
        Case "pp_fis_alege"
            Macro = "Interfata.AlegeFisier"
        Case "pp_fis_reimprospateaza"
            Macro = "Interfata.Reimprospateaza"
        Case "pp_fis_downloads"
            Macro = "Interfata.DeschideDownloads"
        Case "pp_fis_sablon"
            Macro = "Sabloane.ButonSablon"
        Case "pp_mod_test"
            Macro = "Interfata.ModTest"
        Case "pp_mod_real"
            Macro = "Interfata.ModReal"
        Case "pp_oprire"
            Macro = "Interfata.CereOprireDupaPas"
        Case Else
            If nume Like "pp_sys_#*" Then
                Macro = "Interfata.AlegeSistem"
            ElseIf nume Like "pp_blk_#*" Then
                Macro = "Interfata.ComutaBloc"
            End If
    End Select
End Function

' Tichetul sau eticheta listei de tichete alese in Panou (Config TichetAles); "" = primul Open.
Private Function TichetAles() As String
    TichetAles = BrowserLogica.EtichetaTicheteAlese(Setari.CfgOptional("TichetAles", ""))
End Function

' Formele configurarii: blocate (fara macro) cat ruleaza robotul.
Private Function EsteConfigurare(ByVal nume As String) As Boolean
    EsteConfigurare = (nume Like "pp_sys_*" Or nume Like "pp_sursa_*" Or nume Like "pp_fis_*" Or nume Like "pp_tic_*" Or _
                       nume Like "pp_mod_*" Or nume Like "pp_blk_*" Or _
                       nume = "pp_oprire" Or nume = "pp_modifica" Or nume = "pp_cfg_restrange" Or nume = "pp_inapoi")
End Function

' =====================================================================
'  Aranjarea dupa marimea ferestrei (niciodata cat ruleaza robotul)
' =====================================================================
Public Sub Aranjeaza(Optional ByVal fortat As Boolean = False)
    Dim ws As Worksheet
    Dim s As Shape, u As Shape
    Dim linii As Variant, p As Variant
    Dim w As Long, h As Long, i As Long, pt10 As Long, nrErr As Long
    Dim opt As String, rez As String, vazute As String, nume As String, descr As String
    Dim t0 As Double
    Dim ecran As Boolean, lipsa As Boolean
    Static inAranjare As Boolean

    If Flux.InRulare Then Exit Sub
    If inAranjare Then Exit Sub
    ecran = Application.ScreenUpdating
    On Error GoTo Eroare
    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Sub
    ' masura are sens doar pe Panou (zoom-ul si capetele sunt ale foii active); la activare se aranjeaza din nou
    If Not ActiveSheet Is ws Then Exit Sub
    inAranjare = True
    If ActiveWindow.Zoom <> 100 Then ActiveWindow.Zoom = 100
    If Not Fereastra.ZonaVizibila(w, h) Then GoTo Gata
    opt = Optiuni()
    If Not fortat And Not mDeAranjat And Abs(w - mUltW) <= TOLERANTA And Abs(h - mUltH) <= TOLERANTA _
       And opt = mUltOpt Then GoTo Gata

    t0 = Cronometru()
    Application.ScreenUpdating = False
    rez = PanouAranjare.Aranjeaza(w, h, opt)
    linii = Split(rez, vbLf)
    vazute = "|"
    For i = LBound(linii) To UBound(linii)
        p = Split(CStr(linii(i)), "|")
        If UBound(p) = 5 Then
            nume = CStr(p(0))
            Set s = Nothing
            On Error Resume Next
            Set s = ws.Shapes(nume)
            On Error GoTo Eroare
            If s Is Nothing Then
                lipsa = True
            Else
                Asaza s, CSng(p(1)), CSng(p(2)), CSng(p(3)), CSng(p(4))
                pt10 = CLng(p(5))
                If pt10 > 0 Then s.TextFrame2.TextRange.Font.Size = pt10 / 10
                s.Visible = msoTrue
                vazute = vazute & nume & "|"
                If nume Like "pp_seg_#*" Then
                    Set u = Nothing
                    On Error Resume Next
                    Set u = ws.Shapes(Replace(nume, "pp_seg_", "pp_umplere_"))
                    On Error GoTo Eroare
                    If Not u Is Nothing Then
                        Asaza u, s.Left, s.Top, s.Width, s.Height
                        vazute = vazute & u.Name & "|"
                    End If
                End If
            End If
        End If
    Next i
    ' ce nu e in aranjare se ascunde (umplerile le arata RedaStare, dupa procent)
    For Each s In ws.Shapes
        If Left$(s.Name, 3) = "pp_" Then
            If InStr(vazute, "|" & s.Name & "|") = 0 And s.Visible = msoTrue Then s.Visible = msoFalse
        End If
    Next s
    If lipsa Then
        ' cineva a sters o forma: desenez din nou (o singura data)
        If Not mDeAranjat Then
            Deseneaza
            inAranjare = False
            Aranjeaza True
            Application.ScreenUpdating = ecran
            Exit Sub
        End If
    End If

    ws.ScrollArea = "A1"
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    mUltW = w
    mUltH = h
    mUltOpt = opt
    mDeAranjat = False
    Reda
    Jurnal.NotaLenta "Aranjeaza panou", Cronometru() - t0, 0.3
Gata:
    inAranjare = False
    Application.ScreenUpdating = ecran
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    inAranjare = False
    Application.ScreenUpdating = ecran
    Err.Raise nrErr, "Pupitru.Aranjeaza", descr
End Sub

' Verificarea la 1 s (Fereastra.VerificaMarime): rearanjeaza doar daca s-a schimbat marimea zonei vizibile.
Public Sub AranjeazaDacaMarimea()
    Dim ws As Worksheet
    Dim w As Long, h As Long

    If Flux.InRulare Then Exit Sub
    On Error GoTo Gata
    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Sub
    If Not ActiveSheet Is ws Then Exit Sub
    If Not Fereastra.ZonaVizibila(w, h) Then Exit Sub
    If Not mDeAranjat And ActiveWindow.Zoom = 100 And Abs(w - mUltW) <= TOLERANTA And Abs(h - mUltH) <= TOLERANTA Then Exit Sub
    Aranjeaza
Gata:
End Sub

' Pozitia si marimea unei forme; colturile rotunjite raman de ~6 pt oricare ar fi marimea.
Private Sub Asaza(ByVal s As Shape, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim m As Single

    If s.Left <> x Then s.Left = x
    If s.Top <> y Then s.Top = y
    If s.Width <> w Then s.Width = w
    If s.Height <> h Then s.Height = h
    If s.AutoShapeType = msoShapeRoundedRectangle Then
        m = w
        If h < m Then m = h
        If m > 0 Then
            If RAZA / m > 0.5 Then
                s.Adjustments(1) = 0.5
            Else
                s.Adjustments(1) = RAZA / m
            End If
        End If
    End If
End Sub

' Optiunile pentru PanouAranjare.Aranjeaza (cheie=valoare;...), din Config si din PanouDate.
Private Function Optiuni() As String
    Dim o As String, stare As String, blk As String, active As String
    Dim tichete As Boolean

    CitesteDate
    stare = StareCod()
    tichete = EditorPasi.ModTichete()
    CitesteBlocuri Setari.ProfilActiv(), blk, active
    o = "stare=" & stare
    o = o & ";mod=" & IIf(Setari.CfgBoolOptional("DryRun", True), "test", "real")
    o = o & ";sursa=" & IIf(tichete, "tichete", "fisiere")
    o = o & ";tichet=" & TichetAles()
    o = o & ";cfg=" & IIf(DS(PD_CFG) = "deschis", "deschis", "strans")
    o = o & ";sisteme=" & ListaSisteme()
    o = o & ";sistem=" & EtichetaSistem(tichete, Setari.ProfilActiv(), False)
    o = o & ";blocuri=" & blk
    o = o & ";segmente=" & Segmente(stare, active)
    o = o & ";pas5=" & IIf(DS(PD_PAS5) = "1", "1", "0")
    o = o & ";atentie=" & IIf(Len(DS(PD_ATENTIE)) > 0, "1", "0")
    o = o & ";sablon=" & IIf(DS(PD_SABLON) = "1", "1", "0")
    o = o & ";recent=" & IIf(AreRezultate(), "3", "0")
    o = o & ";continua=" & DN(PD_PAS_OPRIT)
    o = o & ";lista=" & BrowserLogica.NumarTicheteInLista(DS(PD_LISTA_RAMASA))
    Optiuni = o
End Function

' Sistemele din Config, unite cu ","; peste 8, al 8-lea loc e "Alte (n)...".
Private Function ListaSisteme() As String
    Dim p As Variant
    Dim lista As Collection
    Dim i As Long
    Dim s As String

    Set lista = Setari.Profile()
    For Each p In lista
        i = i + 1
        If i = 8 And lista.Count > 8 Then
            s = s & ",Alte (" & (lista.Count - 7) & ")..."
            Exit For
        End If
        If i > 1 Then s = s & ","
        s = s & Curat(CStr(p))
    Next p
    ListaSisteme = s
End Function

' Blocurile sistemului (toate, unite cu ",") si cele care ruleaza (unite cu vbLf).
Private Sub CitesteBlocuri(ByVal profil As String, ByRef toate As String, ByRef active As String)
    Dim foaie As Worksheet
    Dim b As Variant
    Dim sarite As String

    toate = ""
    active = ""
    Set mBlocuri = New Collection
    mSarite = ""
    On Error GoTo Gata
    Set foaie = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If foaie Is Nothing Then Exit Sub
    Set mBlocuri = EditorPasi.Blocuri(foaie)
    sarite = EditorPasi.BlocuriSariteEfective(profil)
    mSarite = sarite
    For Each b In mBlocuri
        If Len(toate) > 0 Then toate = toate & ","
        toate = toate & Curat(CStr(b))
        If Not EditorPasi.InLista(CStr(b), sarite) Then
            If Len(active) > 0 Then active = active & vbLf
            active = active & Curat(CStr(b))
        End If
    Next b
Gata:
End Sub

' Segmentele barei: inainte de rulare, blocurile care vor rula; dupa pornire, blocurile pasilor rularii.
Private Function Segmente(ByVal stare As String, ByVal active As String) As String
    Dim bp As String

    bp = DS(PD_BLOCURI_PASI)
    If stare = "pregatit" Or Len(bp) = 0 Then
        Segmente = PanouAranjare.ListaBlocuri(active)
    Else
        Segmente = PanouAranjare.ListaBlocuri(Curat(bp))
    End If
End Function

' Numele intra in liste cu "," / ";" / "=": acestea devin spatii.
Private Function Curat(ByVal s As String) As String
    Curat = Replace(Replace(Replace(s, ",", " "), ";", " "), "=", " ")
End Function

Private Function AreRezultate() As Boolean
    Dim wsR As Worksheet

    On Error Resume Next
    Set wsR = Foi.FoaieDupaNume(Foi.FOAIE_REZ)
    If wsR Is Nothing Then Exit Function
    AreRezultate = (wsR.Cells(wsR.Rows.Count, Foi.R_FISIER).End(xlUp).Row > Foi.RAND_CAP_REZ)
End Function

' Pastila sistemului din bara de sus: "S4 . PHL"; in Process tickets mode, pana alege formularul: "Formular".
Private Function EtichetaSistem(ByVal tichete As Boolean, ByVal profil As String, ByVal cuSid As Boolean) As String
    Dim sid As String

    If tichete And Not Flux.SistemAlesInRulare() Then
        EtichetaSistem = "Formular"
    ElseIf Len(profil) = 0 Or Setari.ProfilGol() Then
        EtichetaSistem = "-"
    Else
        EtichetaSistem = Curat(profil)
        If cuSid Then
            On Error Resume Next
            sid = Setari.ValoarePentruProfil("SapTitluContine", profil)
            On Error GoTo 0
            If Len(sid) > 0 Then EtichetaSistem = EtichetaSistem & " " & ChrW(183) & " " & sid
        End If
    End If
End Function

Private Function PanouCuForme() As Worksheet
    Dim ws As Worksheet
    Dim s As Shape

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(Interfata.FOAIE_PANOU)
    If ws Is Nothing Then Exit Function
    Set s = ws.Shapes("pp_bara")
    If s Is Nothing Then Exit Function
    Set PanouCuForme = ws
End Function

' =====================================================================
'  Redarea: texte, culori si macro-uri dupa stare (fara mutari)
' =====================================================================
Public Sub Reda()
    Dim ws As Worksheet
    Dim stare As String, blk As String, active As String
    Dim ruleaza As Boolean, ecran As Boolean

    ecran = Application.ScreenUpdating
    On Error GoTo Gata
    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Sub
    If Not Flux.InRulare Then Application.ScreenUpdating = False
    CitesteDate
    stare = StareCod()
    ruleaza = (stare = "ruleaza")
    mReal = Not Setari.CfgBoolOptional("DryRun", True)
    mTichete = EditorPasi.ModTichete()
    mProfil = Setari.ProfilActiv()
    CitesteBlocuri mProfil, blk, active

    RedaBara ws
    RedaStareCard ws, stare, True
    RedaButoane ws, stare
    RedaConfig ws, ruleaza
    RedaRezumat ws
    RedaRecent ws
    Actiuni ws, ruleaza, (DS(PD_PAS5) = "1")
    mStareRedata = stare
Gata:
    Application.ScreenUpdating = ecran
End Sub

' Cat ruleaza: doar starea (cuvant, timp, detaliu, bara, pas, cifre). Fara Activate, Select, dialoguri.
Public Sub RedaStare()
    Dim ws As Worksheet
    Dim stare As String

    On Error GoTo Gata
    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Sub
    CitesteDate
    stare = StareCod()
    If stare <> mStareRedata Then
        Reda                ' inceput / sfarsit de rulare: butoanele, culorile, configurarea blocata
        Exit Sub
    End If
    RedaStareCard ws, stare, False
    If DS(PD_PAS5) = "1" Then RedaPorneste ws, stare
Gata:
End Sub

Private Sub RedaBara(ByVal ws As Worksheet)
    Dim s As Shape

    Txt ws, "pp_titlu", "ROBOT SAP", PP_TEXT
    Txt ws, "pp_versiune", PanouAranjare.VersiuneDinNume(ThisWorkbook.Name), PP_TEXT2
    Set s = F(ws, "pp_sistem")
    If Not s Is Nothing Then
        PuneFundal s, PP_CAMP
        PuneText s, EtichetaSistem(mTichete, mProfil, True), PP_TEXT2
    End If
    Set s = F(ws, "pp_mod")
    If Not s Is Nothing Then
        If mReal Then
            PuneFundal s, PP_REAL
            PuneText s, "REAL", PP_REAL_PE
        Else
            PuneFundal s, PP_TEST
            PuneText s, "TEST", PP_TEXT
        End If
    End If
    Fila ws, "pp_tab_config", ChrW(9881) & " Config"
    Fila ws, "pp_tab_pasi", ChrW(9776) & " Pasi"
    Fila ws, "pp_tab_log", ChrW(9636) & " Log"
    Fila ws, "pp_tab_rezultate", ChrW(9638) & " Rezultate"
    Fila ws, "pp_foi", "Foi " & ChrW(9662)
    Fila ws, "pp_unelte", ChrW(8943)
    Set s = F(ws, "pp_concentrare")
    If Not s Is Nothing Then
        If Setari.CfgBoolOptional("ModConcentrare", False) Then
            PuneFundal s, PP_ALES_FUNDAL
            PuneText s, ChrW(10530), PP_ALES_TEXT
        Else
            PuneFundal s, -1
            PuneText s, ChrW(10530), PP_TEXT2
        End If
    End If
    Set s = F(ws, "pp_linie_real")
    If Not s Is Nothing Then PuneFundal s, PP_REAL
End Sub

Private Sub Fila(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String)
    Dim s As Shape

    Set s = F(ws, nume)
    If s Is Nothing Then Exit Sub
    PuneFundal s, -1
    PuneText s, text, PP_TEXT2
End Sub

' Cardul starii. complet = False: doar ce se schimba in rulare.
Private Sub RedaStareCard(ByVal ws As Worksheet, ByVal stare As String, ByVal complet As Boolean)
    Dim s As Shape
    Dim culoare As Long, pas As Long, total As Long, secunde As Long
    Dim det As String, t As String, comenzi As String, facturi As String, tichet As String, ultima As String
    Dim start As Variant

    culoare = CuloareStare(stare)
    Set s = F(ws, "pp_stare_punct")
    If Not s Is Nothing Then PuneFundal s, IIf(stare = "pregatit", PP_ESTOMPAT, IIf(stare = "oprit", PP_STOP, culoare))
    Txt ws, "pp_stare_cuvant", PanouAranjare.TextStare(stare, DN(PD_PAS_OPRIT)), culoare

    ' timpul: in rulare de la pornire, dupa rulare durata ei
    t = " "
    start = D(PD_START)
    If stare = "ruleaza" And IsDate(start) Then
        secunde = DateDiff("s", CDate(start), Now)
        t = PanouAranjare.TimpScurs(secunde)
    ElseIf stare <> "pregatit" And Len(DS(PD_DURATA)) > 0 Then
        t = PanouAranjare.TimpScurs(DN(PD_DURATA))
    End If
    Txt ws, "pp_stare_timp", t, PP_TEXT2

    det = DS(PD_DETALIU)
    If Len(det) = 0 Then det = DetaliuImplicit(stare)
    Txt ws, "pp_stare_detaliu", det, IIf(stare = "oprit", PP_EROARE_TEXT, PP_TEXT2)

    pas = DN(PD_PAS)
    total = DN(PD_TOTAL)
    RedaBloc ws, stare, pas, total

    comenzi = DS(PD_COMENZI)
    facturi = DS(PD_FACTURI)
    tichet = DS(PD_TICHET)
    Txt ws, "pp_comenzi", IIf(Len(comenzi) = 0, "-", comenzi), PP_TEXT
    Txt ws, "pp_facturi", IIf(Len(facturi) = 0, "-", facturi), PP_TEXT
    Txt ws, "pp_tichet", IIf(Len(tichet) = 0, "-", tichet), PP_TEXT
    t = IIf(Len(comenzi) = 0, "-", comenzi) & " comenzi  " & ChrW(183) & "  " & IIf(Len(facturi) = 0, "-", facturi) & " facturi"
    If Len(tichet) > 0 Then t = t & "  " & ChrW(183) & "  " & tichet
    Txt ws, "pp_cifre_linie", t, PP_TEXT2

    If Not complet Then Exit Sub
    ultima = DS(PD_ULTIMA)
    If IsDate(D(PD_ULTIMA)) Then ultima = Cand(D(PD_ULTIMA), True)
    Txt ws, "pp_cifre_titlu", "ULTIMA RULARE" & IIf(Len(ultima) > 0, "  " & ChrW(183) & "  " & UCase$(ultima), ""), PP_ESTOMPAT
    Txt ws, "pp_comenzi_et", "COMENZI", PP_ESTOMPAT
    Txt ws, "pp_facturi_et", "FACTURI", PP_ESTOMPAT
    Txt ws, "pp_tichet_et", "TICHET", PP_ESTOMPAT
    Txt ws, "pp_atentie", ChrW(9888) & " " & DS(PD_ATENTIE), PP_REAL_TEXT
    Txt ws, "pp_copyright", TEXT_COPYRIGHT, PP_ESTOMPAT
End Sub

' Bara pe blocuri, "Pasul X din Y" si blocul curent.
Private Sub RedaBloc(ByVal ws As Worksheet, ByVal stare As String, ByVal pas As Long, ByVal total As Long)
    Dim s As Shape, u As Shape
    Dim seg As Variant, umpl As Variant, poz As Variant
    Dim n As Long, i As Long, k As Long, curent As Long, pasIn As Long, pasiIn As Long
    Dim lista As String, bp As String, bloc As String, active As String, blk As String

    bp = DS(PD_BLOCURI_PASI)
    If stare = "pregatit" Or Len(bp) = 0 Then
        CitesteBlocuri Setari.ProfilActiv(), blk, active
        lista = Segmente(stare, active)
    Else
        lista = Segmente(stare, "")
    End If
    If Len(lista) > 0 Then
        seg = Split(lista, ",")
        n = UBound(seg) + 1
    End If
    If n > MAX_SEG Then n = MAX_SEG
    If stare <> "pregatit" Then AsazaSegmente ws, n

    k = pas
    If stare = "gata" Then k = total
    If stare <> "pregatit" And Len(bp) > 0 And k > 0 Then
        poz = Split(PanouAranjare.PozitieInBlocuri(Curat(bp), k), ",")
        curent = CLng(poz(0))
        pasIn = CLng(poz(1))
        pasiIn = CLng(poz(2))
        bloc = BloculPasului(bp, k)
    End If
    If n > 0 Then umpl = Split(PanouAranjare.UmplereBlocuri(n, curent, pasIn, pasiIn, stare), ",")

    For i = 1 To n
        Set s = F(ws, "pp_seg_" & i)
        Set u = G(ws, "pp_umplere_" & i)
        If Not s Is Nothing And Not u Is Nothing Then
            If CLng(umpl(i - 1)) <= 0 Then
                If u.Visible = msoTrue Then u.Visible = msoFalse
            Else
                u.Width = s.Width * CLng(umpl(i - 1)) / 100
                If stare = "gata" Then
                    PuneFundal u, PP_TEST
                ElseIf stare = "oprit" And i = curent Then
                    PuneFundal u, PP_STOP
                Else
                    PuneFundal u, PP_ACCENT
                End If
                If u.Visible = msoFalse Then u.Visible = msoTrue
            End If
        End If
        Txt ws, "pp_seg_et_" & i, PanouAranjare.EtichetaScurta(CStr(seg(i - 1))), _
            IIf(i = curent And stare = "ruleaza", PP_TEXT, PP_ESTOMPAT)
    Next i

    If stare = "pregatit" Or total <= 0 Then
        Txt ws, "pp_pas", IIf(n > 0, n & IIf(n = 1, " bloc", " blocuri"), " "), PP_ESTOMPAT
        Txt ws, "pp_bloc", " ", PP_TEXT2
    Else
        Set s = F(ws, "pp_pas")
        If Not s Is Nothing Then PuneVariante s, Array("Pasul " & k & " din " & total, k & " / " & total), PP_TEXT2
        Txt ws, "pp_bloc", IIf(Len(bloc) > 0, bloc, " "), PP_TEXT2
    End If
End Sub

' Cat ruleaza, numarul segmentelor se poate schimba (de ex. dupa formularul din tichet): le impart pe aceeasi pista.
Private Sub AsazaSegmente(ByVal ws As Worksheet, ByVal n As Long)
    Dim s As Shape, et As Shape, et1 As Shape
    Dim i As Long, vizibile As Long
    Dim x0 As Single, x1 As Single, y As Single, h As Single, w As Single, yEt As Single, hEt As Single, ptEt As Single
    Dim cuEtichete As Boolean

    On Error Resume Next
    For i = 1 To MAX_SEG
        Set s = F(ws, "pp_seg_" & i)
        If Not s Is Nothing Then
            vizibile = vizibile + 1
            If vizibile = 1 Then
                x0 = s.Left
                y = s.Top
                h = s.Height
            End If
            If s.Left + s.Width > x1 Then x1 = s.Left + s.Width
        End If
    Next i
    If vizibile = 0 Or vizibile = n Or n = 0 Then Exit Sub
    Set et1 = F(ws, "pp_seg_et_1")
    cuEtichete = Not (et1 Is Nothing)
    If cuEtichete Then
        ' randul etichetelor (asezat de Aranjeaza pe pp_seg_et_1): si etichetele care n-au fost asezate il primesc
        yEt = et1.Top
        hEt = et1.Height
        ptEt = et1.TextFrame2.TextRange.Font.Size
    End If
    w = (x1 - x0 - (n - 1) * 3) / n
    If w < 2 Then Exit Sub
    For i = 1 To MAX_SEG
        Set s = G(ws, "pp_seg_" & i)
        Set et = G(ws, "pp_seg_et_" & i)
        If Not s Is Nothing Then
            If i <= n Then
                Asaza s, x0 + (i - 1) * (w + 3), y, w, h
                s.Visible = msoTrue
                With G(ws, "pp_umplere_" & i)
                    .Left = s.Left
                    .Top = s.Top
                    .Height = s.Height
                End With
            Else
                s.Visible = msoFalse
                G(ws, "pp_umplere_" & i).Visible = msoFalse
            End If
        End If
        If Not et Is Nothing Then
            If i <= n And cuEtichete And w >= 40 Then
                et.Left = x0 + (i - 1) * (w + 3)
                et.Width = w
                et.Top = yEt
                et.Height = hEt
                et.TextFrame2.TextRange.Font.Size = ptEt
                et.Visible = msoTrue
            Else
                et.Visible = msoFalse
            End If
        End If
    Next i
End Sub

' Blocul pasului k (pasii fara bloc continua blocul de dinainte).
Private Function BloculPasului(ByVal bp As String, ByVal k As Long) As String
    Dim p As Variant
    Dim i As Long

    p = Split(bp, vbLf)
    If k > UBound(p) + 1 Then k = UBound(p) + 1
    For i = k - 1 To 0 Step -1
        If Len(Trim$(Replace(CStr(p(i)), vbCr, ""))) > 0 Then
            BloculPasului = Trim$(Replace(CStr(p(i)), vbCr, ""))
            Exit Function
        End If
    Next i
End Function

Private Function CuloareStare(ByVal stare As String) As Long
    Select Case stare
        Case "ruleaza", "stoptest"
            CuloareStare = PP_ACCENT
        Case "oprit"
            CuloareStare = PP_EROARE_TEXT
        Case "gata"
            CuloareStare = PP_GATA_TEXT
        Case Else
            CuloareStare = PP_TEXT2
    End Select
End Function

Private Function DetaliuImplicit(ByVal stare As String) As String
    Select Case stare
        Case "pregatit"
            DetaliuImplicit = "Apasa PORNESTE."
        Case "oprit"
            DetaliuImplicit = "Rezolva in SAP, apoi Continua."
        Case "stoptest"
            DetaliuImplicit = "Testul s-a oprit inaintea pasului care creeaza documente."
        Case Else
            DetaliuImplicit = " "
    End Select
End Function

' Un singur buton principal pe stare (spec 6.2).
Private Sub RedaButoane(ByVal ws As Worksheet, ByVal stare As String)
    Dim s As Shape
    Dim n As Long

    RedaPorneste ws, stare

    Set s = F(ws, "pp_opreste")
    If Not s Is Nothing Then
        If stare = "ruleaza" Or stare = "oprit" Then
            PuneFundal s, PP_STOP
            PuneVariante s, Array(ChrW(9632) & " OPRESTE", ChrW(9632)), PP_TEXT
        Else
            PuneFundal s, PP_CAMP
            PuneVariante s, Array(ChrW(9632) & " OPRESTE", ChrW(9632)), PP_ESTOMPAT
        End If
    End If

    Set s = F(ws, "pp_continua")
    If Not s Is Nothing Then
        n = DN(PD_PAS_OPRIT)
        PuneFundal s, IIf(mReal, PP_REAL, PP_TEST)
        If n > 0 Then
            PuneVariante s, Array(ChrW(9654) & " Continua de la pasul " & n, ChrW(9654) & " Continua (" & n & ")", _
                                  ChrW(9654) & " " & n), IIf(mReal, PP_REAL_PE, PP_TEXT)
        Else
            PuneVariante s, Array(ChrW(9654) & " Continua de la un pas...", ChrW(9654) & " Continua...", _
                                  ChrW(9654) & " ..."), IIf(mReal, PP_REAL_PE, PP_TEXT)
        End If
    End If
    Txt ws, "pp_continua_alt", "alt pas...", PP_ACCENT
    RedaContinuaLista ws
    RedaSentryPe ws
    Txt ws, "pp_avert_real", ChrW(9888) & " Mod REAL: creeaza comenzi si facturi in SAP.", PP_REAL_TEXT
    Txt ws, "pp_nota", "Oprire: tasta Pause sau mouse-ul in coltul stanga-sus.", PP_ESTOMPAT
    Txt ws, "pp_moduri", "Alte moduri " & ChrW(9662), PP_TEXT2
End Sub

' v3.77: "Continua lista": dupa oprirea unei liste de tichete, sare peste tichetul oprit si continua cu cele ramase.
' v3.80: butonul SENTRY MODE (Sentry.Comuta). Oprit: albastru inchis; pornit: albastru plin, cu ora ultimei verificari;
' pornit, dar fara legatura sau cu o lista necitita: rosu. Sentry il redeseneaza la fiecare verificare (RedaSentry).
Public Sub RedaSentry()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = PanouCuForme()
    If ws Is Nothing Then Exit Sub
    RedaSentryPe ws
End Sub

Private Sub RedaSentryPe(ByVal ws As Worksheet)
    Dim s As Shape
    Dim ora As String, semn As String

    Set s = F(ws, "pp_sentry")
    If s Is Nothing Then Exit Sub
    s.Line.Visible = msoFalse
    semn = ChrW(9673) & " "
    If Not Sentry.Activ() Then
        PuneFundal s, PP_ALES_FUNDAL
        PuneVariante s, Array(ChrW(9678) & " SENTRY MODE", ChrW(9678) & " SENTRY", ChrW(9678)), PP_ALES_TEXT
        Exit Sub
    End If
    ora = Sentry.OraVerificare()
    If Sentry.InPauza() Then                    ' v3.81: verifica in continuare, dar nu porneste tichete; clic = reia
        PuneFundal s, PP_REAL
        PuneVariante s, Array(ChrW(9208) & " SENTRY: pauza (reia)", ChrW(9208) & " SENTRY", ChrW(9208)), PP_REAL_PE
    ElseIf Sentry.Problema() Then
        PuneFundal s, PP_STOP
        PuneVariante s, Array(semn & "SENTRY: fara legatura", semn & "SENTRY " & ChrW(9888), semn), PP_TEXT
    Else
        PuneFundal s, PP_ACCENT
        PuneVariante s, Array(semn & "SENTRY activ" & IIf(Len(ora) > 0, " " & ora, ""), semn & "SENTRY", semn), PP_TEXT
    End If
End Sub

Private Sub RedaContinuaLista(ByVal ws As Worksheet)
    Dim s As Shape
    Dim rest As String, prim As String, sag As String
    Dim n As Long

    Set s = F(ws, "pp_continua_lista")
    If s Is Nothing Then Exit Sub
    rest = BrowserLogica.ListaTicheteCurata(DS(PD_LISTA_RAMASA))
    n = BrowserLogica.NumarTicheteInLista(rest)
    prim = BrowserLogica.PrimulTichetDinLista(rest)
    sag = ChrW(9654) & ChrW(9654) & " "
    PuneFundal s, PP_CAMP
    PuneVariante s, Array(sag & "Continua lista cu " & prim & IIf(n > 1, " (+" & (n - 1) & ")", ""), _
                          sag & "Continua lista (" & n & ")", sag & "Lista"), PP_TEXT
End Sub

' PORNESTE: plin in Pregatit / Gata, estompat cat ruleaza, contur dupa o oprire;
' in rularea "Pasi la 5 s" devine Pauza / Reia.
Private Sub RedaPorneste(ByVal ws As Worksheet, ByVal stare As String)
    Dim s As Shape
    Dim eticheta As String

    Set s = F(ws, "pp_porneste")
    If s Is Nothing Then Exit Sub
    s.Line.Visible = msoFalse
    If stare = "ruleaza" And DS(PD_PAS5) = "1" Then
        If DS(PD_PAUZA) = "1" Then
            PuneFundal s, PP_REAL
            PuneVariante s, Array(ChrW(9654) & " Reia", ChrW(9654)), PP_REAL_PE
        Else
            PuneFundal s, PP_CAMP
            PuneVariante s, Array(ChrW(9208) & " Pauza", ChrW(9208)), PP_TEXT
        End If
        Exit Sub
    End If
    eticheta = IIf(mReal, "REAL", "TEST")
    If stare = "ruleaza" Then
        PuneFundal s, PP_CAMP
        PuneVariante s, Array(ChrW(9654) & " PORNESTE (" & eticheta & ")", ChrW(9654) & " PORNESTE", ChrW(9654)), PP_ESTOMPAT
    ElseIf stare = "oprit" Then
        PuneFundal s, -1
        s.Line.Visible = msoTrue
        s.Line.ForeColor.RGB = PP_LINIE
        s.Line.Weight = 1
        PuneVariante s, Array(ChrW(9654) & " PORNESTE (" & eticheta & ")", ChrW(9654) & " PORNESTE", ChrW(9654)), PP_TEXT2
    Else
        PuneFundal s, IIf(mReal, PP_REAL, PP_TEST)
        PuneVariante s, Array(ChrW(9654) & " PORNESTE (" & eticheta & ")", ChrW(9654) & " PORNESTE", ChrW(9654)), _
                     IIf(mReal, PP_REAL_PE, PP_TEXT)
    End If
End Sub

Private Sub RedaConfig(ByVal ws As Worksheet, ByVal blocata As Boolean)
    Dim s As Shape
    Dim p As Variant, b As Variant
    Dim profile As Collection
    Dim i As Long, n As Long, panaLa As Long, culEt As Long, culLeg As Long
    Dim auto As Boolean, ales As Boolean, activ As Boolean, faraSistem As Boolean, toateOpen As Boolean
    Dim t As String

    culEt = IIf(blocata, PP_ESTOMPAT, PP_TEXT2)
    culLeg = IIf(blocata, PP_ESTOMPAT, PP_ACCENT)
    Txt ws, "pp_cfg_titlu", "CONFIGURARE RULARE", PP_ESTOMPAT
    Txt ws, "pp_cfg_blocata", "Blocata cat ruleaza", PP_ESTOMPAT
    Txt ws, "pp_cfg_restrange", "Restrange " & ChrW(9652), culLeg
    Txt ws, "pp_inapoi", ChrW(8592) & " Inapoi", culLeg
    Txt ws, "pp_cfg_et_sistem", "Sistem", culEt
    Txt ws, "pp_cfg_et_sursa", "Sursa", culEt
    Txt ws, "pp_cfg_et_fisier", IIf(mTichete, "Tichet", "Fisier"), culEt
    Txt ws, "pp_cfg_et_mod", "Mod", culEt
    Txt ws, "pp_cfg_et_oprire", "Opreste", culEt
    Txt ws, "pp_cfg_et_blocuri", "Blocuri", culEt

    ' Sistem: niciunul ales in Process tickets mode pana nu-l alege formularul
    faraSistem = (mTichete And Not Flux.SistemAlesInRulare()) Or Setari.ProfilGol()
    Set profile = Setari.Profile()
    n = profile.Count
    i = 0
    For Each p In profile
        i = i + 1
        If i > 8 Then Exit For
        Set s = G(ws, "pp_sys_" & i)
        If Not s Is Nothing Then
            If i = 8 And n > 8 Then
                s.AlternativeText = ""          ' = "Alte sisteme": lista (Actiuni)
                ales = Not faraSistem And Not SistemInPrimele(profile, mProfil, 7)
                Opt ws, "pp_sys_" & i, "Alte (" & (n - 7) & ")...", ales, blocata
            Else
                s.AlternativeText = CStr(p)
                ales = Not faraSistem And StrComp(CStr(p), mProfil, vbTextCompare) = 0
                Opt ws, "pp_sys_" & i, CStr(p), ales, blocata
            End If
        End If
    Next p
    Txt ws, "pp_sys_nota", "dupa formular", PP_ESTOMPAT
    Txt ws, "pp_sys_nou", "+ Sistem nou", culLeg

    Opt ws, "pp_sursa_tichete", "Tichete", mTichete, blocata
    Opt ws, "pp_sursa_fisiere", "Fisiere", Not mTichete, blocata
    Opt ws, "pp_tic_primul", "Primul Open", Len(TichetAles()) = 0, blocata
    toateOpen = Setari.CfgBoolOptional("TicheteToateOpen", False)
    Opt ws, "pp_tic_toate", IIf(toateOpen, "", ChrW(9744) & " ") & "Toate tichetele?", toateOpen, blocata
    Opt ws, "pp_tic_ales", PanouAranjare.TextTichetAles(TichetAles()), Len(TichetAles()) > 0, blocata

    Txt ws, "pp_fis_nota", "vine din tichet, la pornire", PP_TEXT2
    auto = Fisier.SursaAutomata()
    Opt ws, "pp_fis_auto", "Ultimul", auto, blocata
    Opt ws, "pp_fis_manual", "Aleg eu", Not auto, blocata
    ButonSecundar ws, "pp_fis_alege", "Alege...", blocata
    ButonSecundar ws, "pp_fis_reimprospateaza", ChrW(8635), blocata
    ButonSecundar ws, "pp_fis_sablon", "Sablon fisier", blocata
    Txt ws, "pp_fis_downloads", "Downloads", culLeg
    t = DS(PD_FISIER)
    Txt ws, "pp_fis_nume", IIf(Len(t) = 0, "-", t), PP_TEXT
    Txt ws, "pp_fis_detalii", Uneste(Array(DS(PD_DOSAR), DS(PD_MODIFICAT), DS(PD_MARIME))), PP_ESTOMPAT
    t = DS(PD_STARE_FISIER)
    Txt ws, "pp_fis_stare", IIf(Len(t) = 0, " ", t), CuloareSemn(t)

    Opt ws, "pp_mod_test", "Test", Not mReal, blocata
    Opt ws, "pp_mod_real", "Real", mReal, blocata, True
    panaLa = CLng(Val(Setari.CfgOptional("RuleazaPanaLaPasul", "0")))
    Txt ws, "pp_oprire", IIf(panaLa > 0, "dupa pasul " & panaLa, "dupa toti pasii") & " " & ChrW(9998), culLeg

    ' Blocuri: activ = bifa pe accent; sarit = x, estompat si taiat
    i = 0
    For Each b In mBlocuri
        i = i + 1
        If i > MAX_SEG Then Exit For
        Set s = G(ws, "pp_blk_" & i)
        If Not s Is Nothing Then
            s.AlternativeText = CStr(b)
            activ = Not EditorPasi.InLista(CStr(b), mSarite)
            If s.Visible = msoTrue Then
                If activ Then
                    PuneFundal s, PP_ALES_FUNDAL
                    PuneVariante s, Array(ChrW(10004) & " " & b, ChrW(10004) & " " & PanouAranjare.EtichetaScurta(CStr(b))), _
                                 IIf(blocata, PP_ESTOMPAT, PP_ALES_TEXT)
                Else
                    PuneFundal s, PP_CAMP
                    PuneVariante s, Array(ChrW(10006) & " " & b, ChrW(10006) & " " & PanouAranjare.EtichetaScurta(CStr(b))), _
                                 PP_ESTOMPAT
                End If
                Taiat s, Not activ
            End If
        End If
    Next b
    Txt ws, "pp_blk_nota", "fara blocuri: ruleaza toti pasii activi", PP_ESTOMPAT
End Sub

Private Function SistemInPrimele(ByVal profile As Collection, ByVal profil As String, ByVal cate As Long) As Boolean
    Dim p As Variant
    Dim i As Long

    For Each p In profile
        i = i + 1
        If i > cate Then Exit Function
        If StrComp(CStr(p), profil, vbTextCompare) = 0 Then
            SistemInPrimele = True
            Exit Function
        End If
    Next p
End Function

' Optiune dintr-un comutator: aleasa = fundal si text de accent, cu bifa (nu doar culoare); altfel sina inchisa.
Private Sub Opt(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal aleasa As Boolean, _
                ByVal blocata As Boolean, Optional ByVal chihlimbar As Boolean = False)
    Dim s As Shape

    Set s = F(ws, nume)
    If s Is Nothing Then Exit Sub
    If aleasa Then
        text = ChrW(10004) & " " & text
        If chihlimbar Then
            PuneFundal s, PP_REAL_FUNDAL
            PuneText s, text, IIf(blocata, PP_ESTOMPAT, PP_REAL_TEXT)
        Else
            PuneFundal s, PP_ALES_FUNDAL
            PuneText s, text, IIf(blocata, PP_ESTOMPAT, PP_ALES_TEXT)
        End If
    Else
        PuneFundal s, PP_CAMP
        PuneText s, text, IIf(blocata, PP_ESTOMPAT, PP_TEXT2)
    End If
End Sub

Private Sub ButonSecundar(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal blocata As Boolean)
    Dim s As Shape

    Set s = F(ws, nume)
    If s Is Nothing Then Exit Sub
    PuneFundal s, PP_CAMP
    PuneText s, text, IIf(blocata, PP_ESTOMPAT, PP_TEXT)
End Sub

Private Sub RedaRezumat(ByVal ws As Worksheet)
    Dim b As Variant
    Dim active As Long

    If F(ws, "pp_rezumat") Is Nothing Then Exit Sub
    For Each b In mBlocuri
        If Not EditorPasi.InLista(CStr(b), mSarite) Then active = active + 1
    Next b
    Txt ws, "pp_rezumat_text", "RULARE   " & PanouAranjare.RezumatConfig(EtichetaSistem(mTichete, mProfil, False), _
        IIf(mTichete, "tichete", "fisiere"), mReal, active, mBlocuri.Count, IIf(mTichete, TichetAles(), ""), _
        Setari.CfgBoolOptional("TicheteToateOpen", False)), PP_TEXT2
    Txt ws, "pp_modifica", "Modifica " & ChrW(9662), PP_ACCENT
End Sub

' Ultimele fisiere: primele 3 randuri din rezumatul foii Rezultate (antet + 3 randuri pe coloana).
Private Sub RedaRecent(ByVal ws As Worksheet)
    Dim wsR As Worksheet
    Dim s As Shape
    Dim v As Variant, rez As Variant, antet As Variant
    Dim c As Long, i As Long, ultim As Long, lat As Long, pt10 As Long
    Dim t As String, x As String
    Dim bold As Boolean

    If F(ws, "pp_recent_card") Is Nothing Then Exit Sub
    Txt ws, "pp_recent_titlu", "REZULTATE RECENTE", PP_ESTOMPAT
    On Error Resume Next
    Set wsR = Foi.FoaieDupaNume(Foi.FOAIE_REZ)
    If Not wsR Is Nothing Then
        ultim = wsR.Cells(wsR.Rows.Count, Foi.R_FISIER).End(xlUp).Row
        If ultim > Foi.RAND_CAP_REZ Then
            v = wsR.Range(wsR.Cells(Foi.RAND_CAP_REZ + 1, 1), wsR.Cells(ultim, Foi.R_NR_COL)).Value
            rez = RezultateLogica.RezumatPeFisier(v, 3)
        End If
    End If
    antet = Array("FISIER", "TICHET", "FACTURI", "SISTEM", "CAND")
    For c = 1 To 5
        Set s = F(ws, "pp_recent_col_" & c)
        If Not s Is Nothing Then
            Masura s, lat, pt10, bold
            t = CStr(antet(c - 1))
            If IsArray(rez) Then
                For i = 1 To UBound(rez, 1)
                    Select Case c
                        Case 1
                            x = CStr(rez(i, 1))
                        Case 2
                            x = CStr(rez(i, 2))
                        Case 3
                            x = CStr(rez(i, 3))
                        Case 4
                            x = CStr(rez(i, 4))
                        Case Else
                            x = Cand(rez(i, 8))
                    End Select
                    If Len(x) = 0 Then x = "-"
                    t = t & vbCr & PanouAranjare.Scurteaza(x, lat, pt10, False)
                Next i
            End If
            ScrieText s, t, PP_TEXT2
            s.TextFrame2.TextRange.Paragraphs(1).Font.Fill.ForeColor.RGB = PP_ESTOMPAT
            s.TextFrame2.TextRange.Paragraphs(1).Font.Bold = msoTrue
        End If
    Next c
End Sub

' "azi 11:20", "ieri 09:05", altfel data (lung: cu anul si ora).
Private Function Cand(ByVal moment As Variant, Optional ByVal lung As Boolean = False) As String
    If Not IsDate(moment) Then Exit Function
    If Int(CDate(moment)) = Date Then
        Cand = "azi " & Format$(moment, "hh:nn")
    ElseIf Int(CDate(moment)) = Date - 1 Then
        Cand = "ieri " & Format$(moment, "hh:nn")
    ElseIf lung Then
        Cand = Format$(moment, "dd.mm.yyyy hh:nn")
    Else
        Cand = Format$(moment, "dd.mm")
    End If
End Function

' Macro-urile formelor clicabile; configurarea fara macro cat ruleaza.
Private Sub Actiuni(ByVal ws As Worksheet, ByVal ruleaza As Boolean, ByVal pas5 As Boolean)
    Dim s As Shape
    Dim m As String

    On Error Resume Next
    For Each s In ws.Shapes
        If Left$(s.Name, 3) = "pp_" Then
            m = Macro(s.Name)
            If Len(m) > 0 Then
                If s.Name Like "pp_sys_#*" And Len(s.AlternativeText) = 0 Then m = "Interfata.AlegeSistemDinLista"
                If s.Name = "pp_porneste" And ruleaza And pas5 Then m = "Interfata.PornestePasCuPas"
                If ruleaza And EsteConfigurare(s.Name) Then m = ""
                If Len(m) = 0 Then
                    s.OnAction = ""
                Else
                    s.OnAction = "'" & ThisWorkbook.Name & "'!" & m
                End If
            End If
        End If
    Next s
End Sub

' =====================================================================
'  Ajutoare pentru forme
' =====================================================================

' Forma vizibila (Nothing daca lipseste sau e ascunsa).
Private Function F(ByVal ws As Worksheet, ByVal nume As String) As Shape
    On Error Resume Next
    Set F = ws.Shapes(nume)
    If F Is Nothing Then Exit Function
    If F.Visible = msoFalse Then Set F = Nothing
End Function

' Forma, vizibila sau nu.
Private Function G(ByVal ws As Worksheet, ByVal nume As String) As Shape
    On Error Resume Next
    Set G = ws.Shapes(nume)
End Function

Private Sub Txt(ByVal ws As Worksheet, ByVal nume As String, ByVal text As String, ByVal culoare As Long)
    Dim s As Shape

    Set s = F(ws, nume)
    If Not s Is Nothing Then PuneText s, text, culoare
End Sub

' Textul, scurtat cu "..." daca nu incape in forma.
Private Sub PuneText(ByVal s As Shape, ByVal text As String, ByVal culoare As Long)
    Dim lat As Long, pt10 As Long
    Dim bold As Boolean

    Masura s, lat, pt10, bold
    ScrieText s, PanouAranjare.Scurteaza(text, lat, pt10, bold), culoare
End Sub

' Primul text din variante care incape (altfel ultimul, scurtat).
Private Sub PuneVariante(ByVal s As Shape, ByVal variante As Variant, ByVal culoare As Long)
    Dim lat As Long, pt10 As Long, i As Long
    Dim bold As Boolean
    Dim t As String

    Masura s, lat, pt10, bold
    For i = LBound(variante) To UBound(variante)
        t = CStr(variante(i))
        If PanouAranjare.LatimeText(t, pt10, bold) <= lat Then
            ScrieText s, t, culoare
            Exit Sub
        End If
    Next i
    ScrieText s, PanouAranjare.Scurteaza(t, lat, pt10, bold), culoare
End Sub

Private Sub Masura(ByVal s As Shape, ByRef lat As Long, ByRef pt10 As Long, ByRef bold As Boolean)
    pt10 = 90
    bold = False
    lat = 0
    On Error Resume Next
    With s.TextFrame2
        pt10 = CLng(.TextRange.Font.Size * 10)
        bold = (.TextRange.Font.Bold = msoTrue)
        lat = CLng(s.Width - .MarginLeft - .MarginRight) - 1
    End With
End Sub

Private Sub ScrieText(ByVal s As Shape, ByVal text As String, ByVal culoare As Long)
    On Error Resume Next
    If Len(text) = 0 Then text = " "
    With s.TextFrame2.TextRange
        If .Text <> text Then .Text = text
        .Font.Fill.ForeColor.RGB = culoare
    End With
End Sub

' Fundalul formei (-1 = fara fundal).
Private Sub PuneFundal(ByVal s As Shape, ByVal fundal As Long)
    On Error Resume Next
    If fundal < 0 Then
        If s.Fill.Visible = msoTrue Then s.Fill.Visible = msoFalse
    Else
        If s.Fill.Visible = msoFalse Then s.Fill.Visible = msoTrue
        If s.Fill.ForeColor.RGB <> fundal Then s.Fill.ForeColor.RGB = fundal
    End If
End Sub

Private Sub Taiat(ByVal s As Shape, ByVal da As Boolean)
    On Error Resume Next
    s.TextFrame2.TextRange.Font.Strike = IIf(da, msoSingleStrike, msoNoStrike)
End Sub

' Culoarea unui rand care incepe cu un semn: bifa verde, atentie chihlimbar, x rosu.
Private Function CuloareSemn(ByVal t As String) As Long
    Select Case Left$(t, 1)
        Case ChrW(10004)
            CuloareSemn = PP_GATA_TEXT
        Case ChrW(9888)
            CuloareSemn = PP_REAL_TEXT
        Case ChrW(10006)
            CuloareSemn = PP_EROARE_TEXT
        Case Else
            CuloareSemn = PP_TEXT2
    End Select
End Function

' Valorile negoale unite cu " . ".
Private Function Uneste(ByVal parti As Variant) As String
    Dim i As Long
    Dim t As String

    For i = LBound(parti) To UBound(parti)
        t = Trim$(CStr(parti(i)))
        If Len(t) > 0 And t <> "-" Then
            If Len(Uneste) > 0 Then Uneste = Uneste & "  " & ChrW(183) & "  "
            Uneste = Uneste & t
        End If
    Next i
    If Len(Uneste) = 0 Then Uneste = " "
End Function

' =====================================================================
'  Meniurile (pop-up nativ: proba v3.41 a mers pe calculatorul utilizatorului)
' =====================================================================
Public Sub ArataMeniu(ByVal elemente As String)
    Dim cb As Object
    Dim linii As Variant
    Dim i As Long, k As Long
    Dim t As String

    On Error GoTo Eroare
    StergeMeniu
    Set cb = Application.CommandBars.Add(Name:=MENIU, Position:=msoBarPopup, Temporary:=True)
    linii = Split(elemente, vbLf)
    For i = LBound(linii) To UBound(linii)
        t = CStr(linii(i))
        k = InStr(t, "|")
        If k > 1 Then
            With cb.Controls.Add(Type:=msoControlButton)
                .Caption = Left$(t, k - 1)
                .OnAction = "'" & ThisWorkbook.Name & "'!" & Mid$(t, k + 1)
            End With
        End If
    Next i
    ' meniul ramane pana la urmatorul (Temporary: dispare la inchiderea Excel); sters imediat, clicul s-ar pierde
    cb.ShowPopup
    Exit Sub
Eroare:
    MsgBox "Nu am putut deschide meniul: " & Err.Description, vbExclamation, "Robot SAP"
End Sub

Private Sub StergeMeniu()
    On Error Resume Next
    Application.CommandBars(MENIU).Delete
End Sub
