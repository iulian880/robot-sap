Attribute VB_Name = "Foi"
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
'  Foi - aspectul si butoanele foilor Config, Log si Rezultate,
'  migrarea lor din formatul vechi (v2) si rezumatul din Rezultate.
'  Rezultate (v3.43): doua vederi pe aceeasi foaie, Rezumat (implicit)
'  si Jurnal, fiecare pe jumatate de ecran; vederea = blocul de coloane
'  ascuns. Datele jurnalului (A-E de la randul 7) nu se muta.
'  Foile de pasi sunt in modulul EditorPasi.
'
'  Toate functiile Asigura... sunt idempotente: se pot rula de oricate
'  ori fara sa strice datele existente.
' =====================================================================

Public Const FOAIE_LOG As String = "Log"
Public Const FOAIE_REZ As String = "Rezultate"

' --- Log: capul de tabel pe randul 6 ---
Public Const RAND_CAP_LOG As Long = 6
Public Const L_ORA As Long = 1
Public Const L_SISTEM As Long = 2
Public Const L_CLASA As Long = 3
Public Const L_TITLU As Long = 4
Public Const L_PAS As Long = 5
Public Const L_TASTE As Long = 6
Public Const L_MESAJ As Long = 7
Public Const L_NR_COL As Long = 7

' --- Rezultate: capul de tabel pe randul 6, rezumatul in dreapta ---
Public Const RAND_CAP_REZ As Long = 6
Public Const R_ORA As Long = 1
Public Const R_SISTEM As Long = 2
Public Const R_FISIER As Long = 3
Public Const R_TIP As Long = 4
Public Const R_NUMAR As Long = 5
Public Const R_NR_COL As Long = 6
Private Const REZUMAT_COL As Long = 7      ' G
Private Const REZUMAT_NR_COL As Long = 8   ' G..N
Private Const REZUMAT_MAX As Long = 25

Private Const LATIME_BUTON As Single = 132

' Rezultate (v3.43): latimile coloanelor (caractere) pe vederi; fiecare vedere incape in ~700 pt (1/2 ecran,
' tools/test_rezultate_static.py). tools/build_v3.py le citeste de aici.
Private Const LATIMI_JURNAL As String = "15,7,28,15,35,16"       ' A..F: Ora, Sistem, Fisier, Tip, Numar / mesaj, Tichet
Private Const LATIMI_REZUMAT As String = "16,22,24,14,8,10,10,13"    ' G..N
Private Const LATIME_BUTON_REZ As Single = 100   ' bara: 6 forme pana la ~646 pt, langa capetele de rand
Private Const ZILE_DE_VERIFICAT As Long = 7
Private Const CAP_REZUMAT_1 As String = "Tichet"                  ' capul G6: marcajul aspectului v3.43
Private Const TXT_REZ_JURNAL As String = "Fiecare comanda, factura si tichet scris de robot. Rosu = DE VERIFICAT (si OPRIT / SARIT: tichet oprit sau sarit), albastru = factura, verde = comanda."
Private Const TXT_REZ_COPIERE As String = "Treci pe Rezumat, selecteaza randul fisierului (cu facturi) si apasa din nou."

' =====================================================================
'  La deschidere: verifica / migreaza / pune butoanele.
'  Intoarce True daca a construit ceva nou.
' =====================================================================
Public Function AsiguraFoi() As Boolean
    Dim p As Variant
    Dim construit As Boolean

    If AsiguraLog() Then construit = True
    If AsiguraRezultate() Then construit = True
    For Each p In Setari.Profile()
        If EditorPasi.AsiguraFoaiePasi(CStr(p)) Then construit = True
    Next p
    If ButoaneConfig(ThisWorkbook.Worksheets(Setari.FOAIE_CONFIG)) Then construit = True
    AsiguraFoi = construit
End Function

' Butonul "Pregateste foile": reface aspectul tuturor foilor (datele raman).
Public Sub PregatesteToate()
    Dim p As Variant
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Setari.AsiguraConfig
    FormateazaConfig ThisWorkbook.Worksheets(Setari.FOAIE_CONFIG)
    AsiguraLog
    FormateazaLog ThisWorkbook.Worksheets(FOAIE_LOG)
    AsiguraRezultate
    FormateazaRezultate ThisWorkbook.Worksheets(FOAIE_REZ)
    For Each p In Setari.Profile()
        EditorPasi.AsiguraFoaiePasi CStr(p)
        EditorPasi.FormateazaPasi ThisWorkbook.Worksheets(Setari.NumeFoaiePasi(CStr(p))), CStr(p)
    Next p
    Interfata.RefaPanou
    Application.ScreenUpdating = ecran
    MsgBox "Foile sunt pregatite. Datele existente au ramas neatinse.", vbInformation, "Robot SAP"
End Sub

' Compatibilitate: butonul vechi "Pregateste" si alte module.
Public Sub ButoanePeFoaie(ByVal ws As Worksheet)
    Select Case True
        Case ws.Name = Setari.FOAIE_CONFIG: ButoaneConfig ws
        Case ws.Name = FOAIE_LOG: ButoaneLog ws
        Case ws.Name = FOAIE_REZ: ButoaneRezultate ws
        Case ws.Name Like Setari.PREFIX_PASI & "*": EditorPasi.ButoanePasi ws
    End Select
End Sub

' =====================================================================
'  CONFIG
' =====================================================================
Public Sub FormateazaConfig(ByVal ws As Worksheet)
    Dim cExp As Long, ultim As Long, r As Long, c As Long
    Dim k As String, tip As String
    Dim tipuri As Object
    Dim valori As Range, celula As Range
    Dim ecran As Boolean, evenimente As Boolean

    ecran = Application.ScreenUpdating
    evenimente = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    cExp = Setari.ColoanaExplicatie(ws)
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Set tipuri = Setari.Tipuri()

    On Error Resume Next
    ws.Cells.FormatConditions.Delete
    ws.Cells.Validation.Delete
    On Error GoTo 0

    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 10
        .Font.Color = CUL_TEXT
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Columns(1), ws.Columns(cExp)).NumberFormat = "@"

    Tema.Banner ws, cExp, "CONFIGURARE", _
        "Comun = valoarea pentru toate sistemele. Ce scrii in coloana unui sistem inlocuieste Comun doar pentru acel sistem " & _
        "(celula devine galbena). Gol = se foloseste Comun."
    Tema.CapTabel ws.Range(ws.Cells(Setari.RAND_CAP_CONFIG, 1), ws.Cells(Setari.RAND_CAP_CONFIG, cExp))

    ws.Columns(1).ColumnWidth = 24
    ws.Columns(2).ColumnWidth = 26
    For c = 3 To cExp - 1
        ws.Columns(c).ColumnWidth = 22
    Next c
    ws.Columns(cExp).ColumnWidth = 100

    For r = Setari.RAND_CAP_CONFIG + 1 To ultim
        k = Trim$(CStr(ws.Cells(r, 1).Value))
        With ws.Range(ws.Cells(r, 1), ws.Cells(r, cExp))
            .Interior.Pattern = xlNone
            .Borders.LineStyle = xlNone
            .Font.Bold = False
            .Font.Size = 10
            .Font.Color = CUL_TEXT
        End With
        If Setari.EsteRandSectiune(k) Then
            ws.Rows(r).RowHeight = 26
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, cExp))
                .Interior.Color = CUL_ACCENT_DESCHIS
                .Font.Color = CUL_NAVY
                .Font.Bold = True
            End With
            ws.Cells(r, cExp).Font.Bold = False
            ws.Cells(r, cExp).Font.Size = 9
            ws.Cells(r, cExp).Font.Color = CUL_SLATE
        ElseIf Len(k) > 0 Then
            ws.Rows(r).RowHeight = 21
            ws.Cells(r, 1).Font.Bold = True
            Set valori = ws.Range(ws.Cells(r, 2), ws.Cells(r, cExp - 1))
            With valori.Borders
                .LineStyle = xlContinuous
                .Color = CUL_GRI
            End With
            ws.Cells(r, 2).Interior.Color = CUL_CARD
            ws.Cells(r, cExp).Font.Size = 9
            ws.Cells(r, cExp).Font.Color = CUL_SLATE

            tip = ""
            If tipuri.Exists(k) Then tip = tipuri(k)
            If tip = "DANU" Then
                Tema.ValidareLista valori, "DA,NU"
            ElseIf tip = "NUM" Then
                ' numerele NU au format text, altfel validarea respinge orice valoare
                valori.NumberFormat = "General"
                For Each celula In valori.Cells
                    If Len(CStr(celula.Value)) > 0 And IsNumeric(celula.Value) Then celula.Value = CDbl(celula.Value)
                Next celula
                Tema.ValidareNumar valori
            ElseIf Left$(tip, 6) = "LISTA:" Then
                Tema.ValidareLista valori, Mid$(tip, 7)
            End If
        End If
    Next r

    ' valoare scrisa pe un sistem = inlocuieste Comun -> galben
    If cExp > 3 And ultim > Setari.RAND_CAP_CONFIG Then
        Tema.RegulaCF ws.Range(ws.Cells(Setari.RAND_CAP_CONFIG + 1, 3), ws.Cells(ultim, cExp - 1)), _
                      "=LEN(C" & (Setari.RAND_CAP_CONFIG + 1) & ")>0", CUL_FUNDAL_AMBRA, CUL_AMBRA_TEXT, True
    End If

    ws.Tab.Color = CUL_SLATE
    Tema.AspectFereastra ws, Setari.RAND_CAP_CONFIG, 1
    ButoaneConfig ws

    Application.EnableEvents = evenimente
    Application.ScreenUpdating = ecran
End Sub

Private Function ButoaneConfig(ByVal ws As Worksheet) As Boolean
    Dim b As Boolean

    If Tema.ButonBara(ws, "btnPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 0, LATIME_BUTON, CUL_NAVY, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnProfilNou", "+ Sistem nou", "Interfata.ProfilNou", 1, LATIME_BUTON, CUL_ACCENT, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnReciteste", Sym(8635) & "Reciteste setarile", "Interfata.Reimprospateaza", 2, LATIME_BUTON, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnImporta", Sym(8681) & "Importa din versiunea veche", "Importa.ImportaDinVersiuneaVeche", 3, LATIME_BUTON + 50, CUL_VERDE, CUL_ALB) Then b = True
    ButoaneConfig = b
End Function

' =====================================================================
'  LOG
' =====================================================================
Public Function AsiguraLog() As Boolean
    Dim ws As Worksheet

    Set ws = FoaieSauNoua(FOAIE_LOG)
    If StrComp(CStr(ws.Cells(1, 1).Value), "Ora", vbTextCompare) = 0 And _
       StrComp(CStr(ws.Cells(1, 2).Value), "Clasa", vbTextCompare) = 0 Then
        ' v2: Ora | Clasa | Titlu | Pas | Taste | Mesaj pe randul 1
        Tema.StergeForme ws
        ws.Columns(L_SISTEM).Insert
        ws.Rows("1:" & (RAND_CAP_LOG - 1)).Insert
        FormateazaLog ws
        AsiguraLog = True
    ElseIf CStr(ws.Cells(RAND_CAP_LOG, 1).Value) <> "Ora" Then
        FormateazaLog ws
        AsiguraLog = True
    End If
    If ButoaneLog(ws) Then AsiguraLog = True
End Function

Public Sub FormateazaLog(ByVal ws As Worksheet)
    Dim zona As Range
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False

    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 9
        .Font.Color = CUL_TEXT
    End With
    Tema.Banner ws, L_NR_COL, "JURNAL", _
        "Fiecare pas al robotului si fiecare fereastra notata de Diagnostic. Randurile noi apar jos. " & _
        "Verde = start, albastru = sfarsit, rosu = oprit cu eroare, gri = Diagnostic."
    ws.Cells(RAND_CAP_LOG, 1).Resize(1, L_NR_COL).Value = _
        Array("Ora", "Sistem", "Clasa fereastra", "Titlu fereastra", "Pas", "Taste", "Mesaj")
    Tema.CapTabel ws.Range(ws.Cells(RAND_CAP_LOG, 1), ws.Cells(RAND_CAP_LOG, L_NR_COL))

    ws.Columns(L_ORA).ColumnWidth = 20
    ws.Columns(L_SISTEM).ColumnWidth = 10
    ws.Columns(L_CLASA).ColumnWidth = 24
    ws.Columns(L_TITLU).ColumnWidth = 42
    ws.Columns(L_PAS).ColumnWidth = 12
    ws.Columns(L_TASTE).ColumnWidth = 26
    ws.Columns(L_MESAJ).ColumnWidth = 110
    ws.Range(ws.Cells(RAND_CAP_LOG + 1, L_ORA), ws.Cells(ws.Rows.Count, L_ORA)).NumberFormat = "dd.mm.yyyy hh:mm:ss"
    ws.Range(ws.Cells(RAND_CAP_LOG + 1, L_SISTEM), ws.Cells(ws.Rows.Count, L_MESAJ)).NumberFormat = "@"

    Set zona = ws.Range(ws.Cells(RAND_CAP_LOG + 1, 1), ws.Cells(ws.Rows.Count, L_NR_COL))
    On Error Resume Next
    zona.FormatConditions.Delete
    On Error GoTo 0
    Tema.RegulaCF zona, "=LEFT($G7,6)=""OPRIT:""", CUL_FUNDAL_ROSU, CUL_ROSU_TEXT, False, False, True
    Tema.RegulaCF zona, "=LEFT($G7,6)=""START.""", CUL_FUNDAL_VERDE, CUL_VERDE_TEXT, True, False, True
    Tema.RegulaCF zona, "=LEFT($G7,8)=""SFARSIT.""", CUL_FUNDAL_ALBASTRU, CUL_ALBASTRU_TEXT, True, False, True
    Tema.RegulaCF zona, "=$E7=""Diagnostic""", -1, CUL_SLATE, False, False, True

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(RAND_CAP_LOG, 1), ws.Cells(ws.Rows.Count, L_NR_COL)).AutoFilter

    ws.Tab.Color = CUL_SLATE
    Tema.AspectFereastra ws, RAND_CAP_LOG, 0
    ButoaneLog ws
    Application.ScreenUpdating = ecran
End Sub

Private Function ButoaneLog(ByVal ws As Worksheet) As Boolean
    Dim b As Boolean

    If Tema.ButonBara(ws, "btnPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 0, LATIME_BUTON, CUL_NAVY, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnStart", Sym(9654) & "Diagnostic ferestre", "Interfata.PornesteDiagnostic", 1, LATIME_BUTON, CUL_VERDE, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnStop", Sym(9632) & "Stop diagnostic", "Interfata.OpresteDiagnostic", 2, LATIME_BUTON, CUL_ROSU, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnCopiaza", Sym(10697) & "Copiaza ultima rulare", "Foi.CopiazaUltimaRulare", 3, LATIME_BUTON, CUL_ACCENT, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnGoleste", Sym(10006) & "Goleste Log", "Interfata.GolesteLog", 4, LATIME_BUTON, CUL_GRI, CUL_TEXT) Then b = True
    ButoaneLog = b
End Function

' Pune in clipboard randurile ultimei rulari (de la ultimul START), separate prin Tab.
Public Sub CopiazaUltimaRulare()
    Dim ws As Worksheet
    Dim v As Variant
    Dim ultim As Long, r As Long, start As Long, c As Long
    Dim text As String, linie As String

    Set ws = ThisWorkbook.Worksheets(FOAIE_LOG)
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim <= RAND_CAP_LOG Then
        MsgBox "Log-ul este gol.", vbInformation, "Robot SAP"
        Exit Sub
    End If

    v = ws.Range(ws.Cells(RAND_CAP_LOG + 1, 1), ws.Cells(ultim, L_NR_COL)).Value
    For r = UBound(v, 1) To 1 Step -1
        If Left$(CStr(v(r, L_MESAJ)), 6) = "START." Then
            start = r
            Exit For
        End If
    Next r
    If start = 0 Then
        MsgBox "Nu gasesc nicio rulare (niciun rand START) in Log.", vbInformation, "Robot SAP"
        Exit Sub
    End If

    text = "Ora" & vbTab & "Sistem" & vbTab & "Clasa" & vbTab & "Titlu" & vbTab & "Pas" & vbTab & "Taste" & vbTab & "Mesaj"
    For r = start To UBound(v, 1)
        linie = ""
        For c = 1 To L_NR_COL
            If c = L_ORA And IsDate(v(r, c)) Then
                linie = linie & Format$(v(r, c), "dd.mm.yyyy hh:nn:ss")
            Else
                linie = linie & Replace(Replace(CStr(v(r, c)), vbCr, " "), vbLf, " ")
            End If
            If c < L_NR_COL Then linie = linie & vbTab
        Next c
        text = text & vbCrLf & linie
    Next r

    Clipboard.Pune text
    MsgBox "Am copiat " & (UBound(v, 1) - start + 1) & " randuri (ultima rulare) in clipboard." & vbCrLf & _
           "Le poti lipi intr-un e-mail sau intr-o conversatie.", vbInformation, "Robot SAP"
End Sub

' =====================================================================
'  REZULTATE
' =====================================================================
Public Function AsiguraRezultate() As Boolean
    Dim ws As Worksheet

    Set ws = FoaieSauNoua(FOAIE_REZ)
    If StrComp(CStr(ws.Cells(1, 1).Value), "Ora", vbTextCompare) = 0 And _
       StrComp(CStr(ws.Cells(1, 2).Value), "Fisier", vbTextCompare) = 0 Then
        ' v2: Ora | Fisier | Tip | Numar pe randul 1
        Tema.StergeForme ws
        ws.Columns(R_SISTEM).Insert
        ws.Rows("1:" & (RAND_CAP_REZ - 1)).Insert
        FormateazaRezultate ws
        AsiguraRezultate = True
    ElseIf CStr(ws.Cells(RAND_CAP_REZ, 1).Value) <> "Ora" Or _
           CStr(ws.Cells(RAND_CAP_REZ, REZUMAT_COL).Value) <> CAP_REZUMAT_1 Then
        ' foaie fara capul jurnalului sau cu aspectul de dinainte de v3.43: datele raman, se reface aspectul
        FormateazaRezultate ws
        AsiguraRezultate = True
    End If
    If ButoaneRezultate(ws) Then AsiguraRezultate = True
    ' vederea: dupa build (ambele blocuri vizibile) Rezumat; altfel cea lasata, cu butoanele colorate dupa ea
    If Not ws.Columns(R_ORA).Hidden And Not ws.Columns(REZUMAT_COL).Hidden Then
        AplicaVedere ws, True
    Else
        AplicaVedere ws, VedereRezumat(ws)
    End If
End Function

Public Sub FormateazaRezultate(ByVal ws As Worksheet)
    Dim zona As Range
    Dim ecran As Boolean
    Dim ultimaCol As Long, ultim As Long

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    ultimaCol = REZUMAT_COL + REZUMAT_NR_COL - 1

    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 10
        .Font.Color = CUL_TEXT
    End With
    ' fostul rezumat avea 8 coloane (G..N): coloana N se goleste
    ws.Range(ws.Cells(1, ultimaCol + 1), ws.Cells(RAND_CAP_REZ + REZUMAT_MAX, ultimaCol + 1)).Clear
    ws.Columns(ultimaCol + 1).ColumnWidth = ws.StandardWidth
    Tema.Banner ws, ultimaCol, "REZULTATE", TXT_REZ_JURNAL
    ' titlul si deasupra rezumatului: in vederea Rezumat coloanele A..F sunt ascunse
    TitluLa ws, REZUMAT_COL, ""
    ws.Cells(RAND_CAP_REZ, 1).Resize(1, R_NR_COL).Value = Array("Ora", "Sistem", "Fisier de intrare", "Tip", "Numar / mesaj", "Tichet")
    Tema.CapTabel ws.Range(ws.Cells(RAND_CAP_REZ, 1), ws.Cells(RAND_CAP_REZ, R_NR_COL))

    AplicaLatimi ws, 1, LATIMI_JURNAL
    ws.Columns(R_NUMAR).WrapText = False             ' un rand pe mesaj: randurile au aceeasi inaltime in ambele vederi
    ws.Columns(R_NUMAR).HorizontalAlignment = xlLeft ' numerele scrise ca numar (pana la v3.30) se vad si ele
    ws.Range(ws.Columns(R_ORA), ws.Columns(R_NUMAR)).VerticalAlignment = xlTop
    ws.Range(ws.Cells(RAND_CAP_REZ + 1, R_ORA), ws.Cells(ws.Rows.Count, R_ORA)).NumberFormat = "dd.mm.yy hh:mm"
    ws.Range(ws.Cells(RAND_CAP_REZ + 1, R_SISTEM), ws.Cells(ws.Rows.Count, R_NUMAR)).NumberFormat = "@"
    ' calea intreaga intr-o coloana ingusta: aliniata la dreapta se vede sfarsitul ei (numele fisierului)
    ws.Range(ws.Cells(RAND_CAP_REZ + 1, R_FISIER), ws.Cells(ws.Rows.Count, R_FISIER)).HorizontalAlignment = xlRight
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim < RAND_CAP_REZ + REZUMAT_MAX Then ultim = RAND_CAP_REZ + REZUMAT_MAX
    ws.Range(ws.Rows(RAND_CAP_REZ + 1), ws.Rows(ultim)).RowHeight = 15

    Set zona = ws.Range(ws.Cells(RAND_CAP_REZ + 1, 1), ws.Cells(ws.Rows.Count, R_NR_COL))
    On Error Resume Next
    zona.FormatConditions.Delete
    On Error GoTo 0
    Tema.RegulaCF zona, "=$D7=""DE VERIFICAT""", CUL_FUNDAL_ROSU, CUL_ROSU_TEXT, True, False, True
    Tema.RegulaCF zona, "=$D7=""FACTURA""", -1, CUL_ALBASTRU_TEXT, False, False, True
    Tema.RegulaCF zona, "=$D7=""COMANDA""", -1, CUL_VERDE_TEXT, False, False, True
    Tema.RegulaCF zona, "=OR($D7=""OPRIT"",$D7=""SARIT"")", -1, CUL_ROSU_TEXT, False, False, True    ' v3.77

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(RAND_CAP_REZ, 1), ws.Cells(ws.Rows.Count, R_NR_COL)).AutoFilter

    ' rezumat
    ws.Cells(RAND_CAP_REZ, REZUMAT_COL).Resize(1, REZUMAT_NR_COL).Value = CapRezumat()
    Tema.CapTabel ws.Range(ws.Cells(RAND_CAP_REZ, REZUMAT_COL), ws.Cells(RAND_CAP_REZ, ultimaCol))
    AplicaLatimi ws, REZUMAT_COL, LATIMI_REZUMAT

    ws.Tab.Color = CUL_VERDE
    Tema.AspectFereastra ws, RAND_CAP_REZ, 0
    Tema.StergeForme ws, "btn"                      ' butoanele de dinainte de v3.43 aveau alte pozitii
    ButoaneRezultate ws
    ActualizeazaRezumat
    AplicaVedere ws, True
    Application.ScreenUpdating = ecran
End Sub

' Capul rezumatului (v3.43); G6 = CAP_REZUMAT_1 e si marcajul aspectului. tools/build_v3.py il citeste de aici.
Private Function CapRezumat() As Variant
    CapRezumat = Array("Tichet", "Fisier", "Numere facturi", "Activitate", "Sistem", "Comenzi", "Facturi", "De verificat")
End Function

' Latimile din lista "w1,w2,..." pe coloanele de la primaCol incolo.
Private Sub AplicaLatimi(ByVal ws As Worksheet, ByVal primaCol As Long, ByVal lista As String)
    Dim p As Variant
    Dim i As Long

    p = Split(lista, ",")
    For i = LBound(p) To UBound(p)
        ws.Columns(primaCol + i - LBound(p)).ColumnWidth = Val(p(i))
    Next i
End Sub

' Titlul si randul de context (ca Tema.Banner) deasupra coloanei col.
Private Sub TitluLa(ByVal ws As Worksheet, ByVal col As Long, ByVal subtitlu As String)
    With ws.Cells(1, col)
        .Value = "REZULTATE"
        .Font.Size = 18
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlBottom
        .IndentLevel = 1
    End With
    With ws.Cells(2, col)
        .Value = subtitlu
        .Font.Size = 9
        .Font.Bold = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
End Sub

Private Function ButoaneRezultate(ByVal ws As Worksheet) As Boolean
    Dim b As Boolean

    If Tema.ButonBara(ws, "btnPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 0, LATIME_BUTON_REZ, CUL_NAVY, CUL_ALB) Then b = True
    If Tema.ButonBara(ws, "btnRezRezumat", "Rezumat", "Foi.RezultateRezumat", 1, LATIME_BUTON_REZ, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnRezJurnal", "Jurnal", "Foi.RezultateJurnal", 2, LATIME_BUTON_REZ, CUL_GRI, CUL_TEXT) Then b = True
    If Tema.ButonBara(ws, "btnRezCopiaza", Sym(10697) & "Copiaza facturile", "Foi.CopiazaFacturile", 3, LATIME_BUTON_REZ, CUL_ACCENT_DESCHIS, CUL_NAVY) Then b = True
    If Tema.ButonBara(ws, "btnRezumat", Sym(8635) & "Reimprospateaza", "Foi.ActualizeazaRezumat", 4, LATIME_BUTON_REZ, CUL_GRI, CUL_TEXT) Then b = True
    ButoaneRezultate = b
End Function

' Vederea Rezumat: coloanele jurnalului (A..F) sunt ascunse.
Public Function VedereRezumat(ByVal ws As Worksheet) As Boolean
    VedereRezumat = ws.Columns(R_ORA).Hidden
End Function

' Arata rezumatul (A..F ascunse) sau jurnalul (G..M ascunse); butoanele arata vederea aleasa.
Private Sub AplicaVedere(ByVal ws As Worksheet, ByVal rezumat As Boolean)
    Dim ecran As Boolean, filtrat As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error Resume Next
    If rezumat Then
        ' filtrul jurnalului ascunde randuri intregi, deci si randuri din rezumat; un rezumat calculat sub filtru
        ' (de ex. la sfarsitul unei rulari) e trunchiat, deci se calculeaza din nou
        filtrat = ws.FilterMode
        If ws.FilterMode Then ws.ShowAllData
        If filtrat Then ActualizeazaRezumat
    End If
    ws.Range(ws.Columns(R_ORA), ws.Columns(R_NR_COL)).Hidden = rezumat
    ws.Range(ws.Columns(REZUMAT_COL), ws.Columns(REZUMAT_COL + REZUMAT_NR_COL - 1)).Hidden = Not rezumat
    Tema.Optiune ws, "btnRezRezumat", "Rezumat", rezumat, True, CUL_ACCENT
    Tema.Optiune ws, "btnRezJurnal", "Jurnal", Not rezumat, True, CUL_ACCENT
    If rezumat Then
        Tema.Culori ws, "btnRezCopiaza", CUL_ACCENT_DESCHIS, CUL_NAVY
    Else
        Tema.Culori ws, "btnRezCopiaza", CUL_FUNDAL_GRI, CUL_TEXT_ESTOMPAT
    End If
    If ActiveSheet Is ws Then
        If rezumat Then
            ActiveWindow.ScrollColumn = REZUMAT_COL
        Else
            ActiveWindow.ScrollColumn = 1
        End If
        ' celula activa ramasa intr-o coloana ascunsa: o tasta ar scrie in date nevazute
        If ActiveCell.EntireColumn.Hidden Then
            If rezumat Then
                ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Select
            Else
                ws.Cells(RAND_CAP_REZ + 1, 1).Select
            End If
        End If
    End If
    Application.ScreenUpdating = ecran
End Sub

' Robotul gaseste ultimul rand din Rezultate cu End(xlUp), care sub un filtru se opreste la ultimul rand VIZIBIL:
' inainte sa citeasca sau sa scrie (pornirea rularii, fiecare rand scris) filtrul se scoate.
Public Sub GolesteFiltrulRezultate()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOAIE_REZ)
    If ws Is Nothing Then Exit Sub
    If ws.FilterMode Then ws.ShowAllData
End Sub

' Butoanele Rezumat / Jurnal.
Public Sub RezultateRezumat()
    AplicaVedere ThisWorkbook.Worksheets(FOAIE_REZ), True
End Sub

Public Sub RezultateJurnal()
    AplicaVedere ThisWorkbook.Worksheets(FOAIE_REZ), False
End Sub

' Eticheta "de verificat": jurnalul, filtrat pe DE VERIFICAT.
Public Sub ArataDeVerificat()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(FOAIE_REZ)
    AplicaVedere ws, False
    On Error Resume Next
    ws.Range(ws.Cells(RAND_CAP_REZ, 1), ws.Cells(ws.Rows.Count, R_NR_COL)).AutoFilter Field:=R_TIP, Criteria1:="DE VERIFICAT"
End Sub

' "Copiaza facturile": facturile randului selectat din rezumat, cate una pe rand, in clipboard.
Public Sub CopiazaFacturile()
    Dim ws As Worksheet
    Dim r As Long, n As Long, ultim As Long
    Dim text As String, fisier As String

    Set ws = ThisWorkbook.Worksheets(FOAIE_REZ)
    If Not ActiveSheet Is ws Or Not VedereRezumat(ws) Then
        MsgBox TXT_REZ_COPIERE, vbInformation, "Robot SAP"
        Exit Sub
    End If
    r = ActiveCell.Row
    ultim = UltimulRandRezumat(ws)
    If r > RAND_CAP_REZ And r <= ultim Then
        Do While r > RAND_CAP_REZ + 1 And Len(CStr(ws.Cells(r, REZUMAT_COL + 1).Value)) = 0
            r = r - 1
        Loop
        fisier = CStr(ws.Cells(r, REZUMAT_COL + 1).Value)
        Do
            text = text & vbCrLf & CStr(ws.Cells(r, REZUMAT_COL + 2).Value)
            r = r + 1
            If r > ultim Then Exit Do
        Loop While Len(CStr(ws.Cells(r, REZUMAT_COL + 1).Value)) = 0
        text = RezultateLogica.FacturiPeRanduri(text)
    End If
    If Len(text) = 0 Then
        MsgBox TXT_REZ_COPIERE, vbInformation, "Robot SAP"
        Exit Sub
    End If
    On Error GoTo Eroare
    Clipboard.Pune text
    n = UBound(Split(text, vbCrLf)) + 1
    MsgBox "Am copiat " & n & IIf(n = 1, " factura", " facturi") & " (" & fisier & ").", vbInformation, "Robot SAP"
    Exit Sub
Eroare:
    MsgBox "Nu am putut copia facturile: " & Err.Description, vbExclamation, "Robot SAP"
End Sub

' Rezumat in dreapta tabelului: pe fisier (cele mai recente sus) + "Azi" in banner.
Public Sub ActualizeazaRezumat()
    Dim ws As Worksheet
    Dim v As Variant, iesire As Variant, foaie As Variant
    Dim ultim As Long, ultimRez As Long, nVer As Long, nRanduri As Long
    Dim aziC As Long, aziF As Long, aziV As Long
    Dim evenimente As Boolean
    Dim azi As Variant
    Dim nrErr As Long
    Dim descr As String

    evenimente = Application.EnableEvents
    On Error GoTo Eroare
    Set ws = ThisWorkbook.Worksheets(FOAIE_REZ)
    Application.EnableEvents = False

    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim > RAND_CAP_REZ Then
        v = ws.Range(ws.Cells(RAND_CAP_REZ + 1, 1), ws.Cells(ultim, R_NR_COL)).Value
        If Not IsArray(v) Then v = Empty
    End If
    ' contoarele de azi (randul de context al rezumatului); si orele scrise ca text, fara Type mismatch
    azi = RezultateLogica.ContoareAzi(v, Now)
    aziC = azi(0)
    aziF = azi(1)
    aziV = azi(2)

    ultimRez = UltimulRandRezumat(ws)
    If ultimRez > RAND_CAP_REZ Then
        ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Resize(ultimRez - RAND_CAP_REZ, REZUMAT_NR_COL).ClearContents
    End If
    iesire = RezultateLogica.RezumatPeFisier(v, REZUMAT_MAX)
    foaie = RezultateLogica.RanduriRezumat(iesire, Now)
    If IsArray(foaie) Then
        nRanduri = UBound(foaie, 1)
        ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Resize(nRanduri, REZUMAT_NR_COL).NumberFormat = "@"
        ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Resize(nRanduri, REZUMAT_NR_COL).Value = foaie
    End If
    nRanduri = Application.Max(nRanduri, REZUMAT_MAX)
    With ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Resize(nRanduri, REZUMAT_NR_COL)
        .Interior.Color = CUL_CARD
        .Font.Size = 9
        .VerticalAlignment = xlTop
        .WrapText = False
    End With
    With ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL).Resize(nRanduri, 1)
        .Font.Bold = True
        .Font.Color = CUL_NAVY
    End With
    With ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL + 2).Resize(nRanduri, 1)
        .Interior.Color = CUL_FUNDAL_ALBASTRU
        .Font.Color = CUL_ALBASTRU_TEXT
    End With
    With ws.Cells(RAND_CAP_REZ + 1, REZUMAT_COL + REZUMAT_NR_COL - 1).Resize(nRanduri, 1)
        .Font.Color = CUL_ROSU_TEXT                  ' De verificat
        .Font.Bold = True
    End With

    ws.Cells(2, REZUMAT_COL).Value = "Ultimele " & REZUMAT_MAX & " de rezultate.   Azi: " & aziC & " comenzi " & _
                                     ChrW(183) & " " & aziF & " facturi " & ChrW(183) & " " & aziV & " de verificat"
    ' eticheta: randuri DE VERIFICAT in ultimele zile (un clic = jurnalul filtrat pe ele)
    nVer = RezultateLogica.DeVerificatRecente(v, ZILE_DE_VERIFICAT, Now)
    If nVer > 0 Then
        Tema.ButonBara ws, "btnRezVerificat", Sym(9888) & nVer & " de verificat", "Foi.ArataDeVerificat", 5, _
                       LATIME_BUTON_REZ, CUL_ROSU, CUL_ALB
    Else
        On Error Resume Next
        ws.Shapes("btnRezVerificat").Delete
        On Error GoTo Eroare
    End If
    Application.EnableEvents = evenimente
    Exit Sub

Eroare:
    ' evenimentele nu raman oprite (ActualizeazaRezumatSigur inghite eroarea)
    nrErr = Err.Number: descr = Err.Description
    Application.EnableEvents = evenimente
    Err.Raise nrErr, "Foi.ActualizeazaRezumat", descr
End Sub

Private Function UltimulRandRezumat(ByVal ws As Worksheet) As Long
    UltimulRandRezumat = Application.Max( _
        ws.Cells(ws.Rows.Count, REZUMAT_COL + 1).End(xlUp).Row, _
        ws.Cells(ws.Rows.Count, REZUMAT_COL + 2).End(xlUp).Row)
End Function

Public Sub ActualizeazaRezumatSigur()
    On Error Resume Next
    ActualizeazaRezumat
End Sub

' =====================================================================
'  Utilitare
' =====================================================================
Public Function FoaieSauNoua(ByVal nume As String, Optional ByVal pozitie As Long = 0) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nume)
    On Error GoTo 0

    If ws Is Nothing Then
        If pozitie > 0 And pozitie <= ThisWorkbook.Worksheets.Count Then
            Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(pozitie))
        Else
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        End If
        ws.Name = nume
    End If
    Set FoaieSauNoua = ws
End Function

Public Function FoaieDupaNume(ByVal nume As String) As Worksheet
    On Error Resume Next
    Set FoaieDupaNume = ThisWorkbook.Worksheets(nume)
End Function

