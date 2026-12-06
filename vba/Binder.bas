Attribute VB_Name = "Binder"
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
'  Binder - dosarul unui tichet Spares (v3.47), doar Windows:
'  toate atasamentele tichetului (API) -> fisierele Excel tiparite in PDF
'  de Excel (potrivite pe pagina, randurile goale ascunse) -> scriptul
'  Python (BinderScript, pornit cu py) le uneste in
'  <DosarSpares>\<numar> <titlu>\Binder1.pdf. Dupa factura, binder-ul
'  devine "<numar> <factura>.pdf". Nimic de aici nu opreste rularea:
'  orice problema e un rand "BINDER ..." in Log.
' =====================================================================

Public Const SABLON_SPARES As String = "Spares"
Public Const SABLON_CHARGEABLE As String = "Chargeable"
Public Const SABLON_JACKR As String = "JackR_EP1"     ' v3.73: VO Invoice Request Form (foile Invoice / Credit)
Public Const SABLON_INTERCOMPANY As String = "Intercompany_EP1"   ' v3.85: HC Central Charge, fara TVA
Public Const SABLON_CONTRACTS As String = "ContractsTeam_EP1"    ' v3.96: VO Invoice Request Form Contracts Team (UK / ROI)
Public Const SABLON_CERERE_PDF As String = "JosefE_EP1"
Public Const SISTEM_SPARES As String = "EP1"          ' Dosar3rdPartyHCGB / DosarShare3rdPartyHCGB: coloana lui in Config
Private Const XL_PDF As Long = 0                       ' xlTypePDF
Private Const MACRO_OPRITE As Long = 3                 ' msoAutomationSecurityForceDisable
Private Const DOSAR_ALEGE As Long = 4                  ' msoFileDialogFolderPicker
Private Const FORMULAR As String = "commercial spares invoice request form"
Private Const CHECKLIST As String = "manual invoice request checklist"
Private Const MARKUP As String = "new mark-up"
Private Const XL_ASCUNSA As Long = 0                   ' xlSheetHidden
Private Const XL_ORIZONTAL As Long = 2                 ' xlLandscape
Private Const MSO_POZA As Long = 13                    ' msoPicture, poza incorporata
Private Const DEP_PORNIRE_SEC As Long = 60            ' v3.92: Python trebuie sa porneasca scriptul in atat (v3.93: si la OCR)
Private Const OCR_LIMITA_SEC As Long = 150             ' v3.93: cel mult atat asteapta Excel OCR-ul (scriptul se opreste singur la 120 s)
Private Const DEP_LIMITA_SEC As Long = 900             ' v3.93: cel mult atat (de la PORNESTE) se asteapta instalarea din fundal
Private mSec As Long, mEv As Boolean, mAl As Boolean, mEc As Boolean   ' setarile Excel puse deoparte
Private mDepGata As Boolean, mDepIncercat As Boolean   ' v3.92: instalarea automata, o data pe sesiune
Private mDepProblema As String                         ' v3.92: ce n-a mers la ea (se adauga la mesajul OCR)
Private mDepRezultat As String                         ' v3.93: fisierul rezultat al verificarii din fundal ("" = nu ruleaza)
Private mDepT0 As Double                               ' v3.93: cand a pornit-o PORNESTE

' Sablon de EP1 care foloseste binder-ul, atasarea PDF-urilor si copia pe share (Spares, Chargeable, JackR_EP1,
' Intercompany_EP1, ContractsTeam_EP1 sau JosefE_EP1).
Public Function EsteSablonEp1(ByVal sablon As String) As Boolean
    EsteSablonEp1 = (StrComp(sablon, SABLON_SPARES, vbTextCompare) = 0 Or _
                     StrComp(sablon, SABLON_CHARGEABLE, vbTextCompare) = 0 Or _
                     StrComp(sablon, SABLON_JACKR, vbTextCompare) = 0 Or _
                     StrComp(sablon, SABLON_INTERCOMPANY, vbTextCompare) = 0 Or _
                     StrComp(sablon, SABLON_CONTRACTS, vbTextCompare) = 0 Or _
                     StrComp(sablon, SABLON_CERERE_PDF, vbTextCompare) = 0)
End Function

' Dosarul ales pentru tichetele 3rd Party HCGB (Config Dosar3rdPartyHCGB; gol = Downloads\3rdPartyHCGB).
Public Function DosarSpares() As String
    Dim d As String

    d = Setari.CfgPentruProfil("Dosar3rdPartyHCGB", SISTEM_SPARES, "")
    If Len(d) = 0 Then d = Setari.CfgPentruProfil("DosarSpares", SISTEM_SPARES, "")
    If Len(d) = 0 Then d = Fisier.DosarDownloads() & "\3rdPartyHCGB"
    If Right$(d, 1) = "\" Then d = Left$(d, Len(d) - 1)
    DosarSpares = d
End Function

' Meniul Panoului: "Dosar 3rdPartyHCGB..." - alegi dosarul; ramane implicit (Config Dosar3rdPartyHCGB).
Public Sub AlegeDosarSpares()
    Dim fd As Object

    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    Set fd = Application.FileDialog(DOSAR_ALEGE)
    fd.Title = "Dosarul pentru tichetele 3rd Party HCGB"
    fd.InitialFileName = DosarSpares() & "\"
    If fd.Show = -1 Then
        Setari.CfgSetPentruProfil "Dosar3rdPartyHCGB", SISTEM_SPARES, fd.SelectedItems(1)
        MsgBox "Dosarele tichetelor 3rd Party HCGB se fac in:" & vbCrLf & DosarSpares(), vbInformation, "Robot SAP"
    End If
    Exit Sub
Eroare:
    MsgBox "Nu pot alege dosarul: " & Err.Description, vbExclamation, "Robot SAP"
End Sub

' Binder-ul tichetului: nu ridica erori (le scrie in Log cu BINDER), in afara de oprirea ceruta de utilizator.
Public Sub FaBinder(ByVal numar As String, ByVal titlu As String, ByVal sysId As String, _
                    Optional ByVal caleCererePdf As String = "")
    Dim lucru As String, tinta As String, script As String, rez As String, motiv As String
    Dim p() As String
    Dim n As Long, cod As Long, nrErr As Long

    On Error GoTo Esec
    If Not Setari.CfgBoolOptional("BinderSpares", True) Then
        Jurnal.Scrie "Binder", "BINDER: oprit din Config (BinderSpares = NU)"
        Exit Sub
    End If
    lucru = Environ$("TEMP") & "\RobotSAP binder\" & BinderLogica.NumeDosar(numar, "")
    StergeDosar lucru
    FaDosar lucru & "\atasamente"
    FaDosar lucru & "\pdf"
    If Len(caleCererePdf) > 0 Then
        CreateObject("Scripting.FileSystemObject").CopyFile caleCererePdf, lucru & "\cerere_principala.pdf", True
    End If
    PompaMesaje
    Tastatura.VerificaOprire
    Interfata.Stare "Binder Spares: descarc atasamentele tichetului " & numar & "..."
    n = Tichete.DescarcaToateAtasamentele(sysId, lucru & "\atasamente")
    Jurnal.Scrie "Binder", "BINDER: " & n & " atasamente descarcate"
    PompaMesaje
    Tastatura.VerificaOprire
    Interfata.Stare "Binder Spares: fisierele Excel in PDF..."
    ExcelInPdf lucru
    PompaMesaje
    Tastatura.VerificaOprire
    AsteaptaDependinte "binder"                         ' v3.93: pypdf si extract-msg, daca inca se instaleaza in fundal
    script = ScrieScript()
    FaDosar DosarSpares()
    tinta = DosarSpares() & "\" & BinderLogica.NumeDosar(numar, titlu)
    Interfata.Stare "Binder Spares: unesc PDF-urile (Python)..."
    motiv = "Python (py) nu porneste: instaleaza Python si pypdf + extract-msg (vezi GHID)"
    cod = CreateObject("WScript.Shell").Run("py -3 """ & script & """ """ & lucru & """ """ & tinta & """", 0, True)
    motiv = ""
    rez = CitesteRezultat(lucru & "\rezultat.txt")
    p = Split(rez & vbTab & vbTab & vbTab & vbTab, vbTab)
    If p(0) = "OK" Then
        Jurnal.Scrie "Binder", "BINDER: " & p(1) & " (" & p(2) & " pagini)" & IIf(Len(p(3)) > 0, " | " & p(3), "")
    ElseIf Len(rez) > 0 Then
        Jurnal.Scrie "Binder", "BINDER: " & rez
    Else
        Jurnal.Scrie "Binder", "BINDER: scriptul Python s-a oprit fara rezultat (cod " & cod & "); lipsesc pypdf / extract-msg?"
    End If
    StergeDosar lucru
    Exit Sub
Esec:
    nrErr = Err.Number
    rez = Err.Description
    On Error Resume Next
    If nrErr <> ERR_OPRIRE Then
        Jurnal.Scrie "Binder", "BINDER: nu am putut face binder-ul tichetului " & numar & ": " & _
                     IIf(Len(motiv) > 0, motiv & " (" & rez & ")", rez)
    End If
    If Len(lucru) > 0 Then StergeDosar lucru           ' atasamentele (date de business) nu raman in TEMP
    On Error GoTo 0
    If nrErr = ERR_OPRIRE Then Err.Raise ERR_OPRIRE, "Binder", rez
End Sub

' Primeste campurile validate de OCR, separate prin TAB. Scanul ramane fisierul sursa.
Public Function CampuriCererePdf(ByVal cale As String) As String
    Dim fso As Object
    Dim tmp As String, rez As String, motiv As String, sursaErr As String
    Dim p() As String
    Dim nrErr As Long
    Dim t0 As Double

    ' v4.04: SENTRY l-a citit deja din timp (acelasi atasament, copiat langa formular de Tichete.DescarcaFormular);
    ' v4.05: sau robotul, la o recunoastere de dinainte a aceluiasi fisier
    rez = OcrPregatit(cale & "." & Tichete.OCR_PREGATIT)
    If Left$(rez, 3) = "OK" & vbTab Then
        Jurnal.Scrie "OCR", "OCR: formularul scanat era deja citit (de SENTRY din timp sau la o recunoastere de dinainte)"
        CampuriCererePdf = Mid$(rez, 4)
        Exit Function
    End If
    rez = ""
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = fso.BuildPath(fso.GetSpecialFolder(2).Path, fso.GetTempName)
    fso.CreateFolder tmp
    t0 = Cronometru()
    On Error GoTo EsecOcr
    fso.CopyFile cale, tmp & "\cerere.pdf"
    Jurnal.Scrie "OCR", "OCR: citesc formularul scanat (Tesseract, cel mult " & OCR_LIMITA_SEC & " s)"
    rez = AsteaptaPython("ocr_ep1 """ & tmp & "\cerere.pdf"" """ & tmp & "\campuri.txt""", tmp & "\campuri.txt", _
                         OCR_LIMITA_SEC, "OCR formular scanat")     ' v3.93: Excel nu mai sta blocat cat lucreaza
    p = Split(rez & vbTab, vbTab)
    If p(0) <> "OK" Then
        motiv = p(1)
        If Len(motiv) = 0 Then motiv = "OCR: Python nu a returnat campurile formularului."
        If InStr(motiv, "lipseste") > 0 Then
            If Len(mDepProblema) > 0 Then motiv = motiv & " Instalarea automata: " & mDepProblema & "."
            UitaDependintele                                     ' v3.93: urmatorul PORNESTE verifica si instaleaza din nou
        End If
        Err.Raise ERR_CONFIG, "Binder", motiv
    End If
    CampuriCererePdf = Mid$(rez, 4)
    Jurnal.Scrie "OCR", "OCR: formularul scanat citit in " & CLng(Cronometru() - t0) & " s"
    ' v4.05: rezultatul ramane langa PDF: o recunoastere din nou (de ex. tichetul amanat la FACTURA_MAIL) nu mai face OCR
    On Error Resume Next
    fso.CopyFile tmp & "\campuri.txt", cale & "." & Tichete.OCR_PREGATIT, True
    Err.Clear
CurataOcr:
    On Error GoTo 0                                 ' v3.94: altfel Err.Raise sare iar in EsecOcr: bucla fara sfarsit
    StergeDosar tmp
    If nrErr <> 0 And nrErr <> ERR_OPRIRE Then
        Jurnal.Scrie "OCR", "OCR: formularul scanat nu s-a putut citi (" & CLng(Cronometru() - t0) & " s): " & motiv
    End If
    If nrErr <> 0 Then Err.Raise nrErr, sursaErr, motiv
    Exit Function
EsecOcr:
    nrErr = Err.Number
    motiv = Err.Description
    sursaErr = Err.Source
    Resume CurataOcr
End Function

' Dosarul tichetului in DosarSpares: "<numar> <titlu>"; fara titlu (de ex. "Continua de la pasul") sau cu
' titlul schimbat intre rulari, cel mai nou dosar care incepe cu numarul. "" daca nu e niciunul.
' (FileSystemObject: numele pot avea caractere pe care Dir$ nu le stie pe orice Windows.)
Public Function DosarTichet(ByVal numar As String, ByVal titlu As String) As String
    Dim fso As Object, sf As Object, ales As Object
    Dim pref As String, cale As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Len(Trim$(titlu)) > 0 Then
        cale = DosarSpares() & "\" & BinderLogica.NumeDosar(numar, titlu)
        If fso.FolderExists(cale) Then
            DosarTichet = cale
            Exit Function
        End If
    End If
    If Not fso.FolderExists(DosarSpares()) Then Exit Function
    pref = BinderLogica.NumeDosar(numar, "") & " "
    For Each sf In fso.GetFolder(DosarSpares()).SubFolders
        If StrComp(Left$(sf.Name, Len(pref)), pref, vbTextCompare) = 0 Then
            If ales Is Nothing Then
                Set ales = sf
            ElseIf sf.DateLastModified > ales.DateLastModified Then
                Set ales = sf
            End If
        End If
    Next sf
    If Not ales Is Nothing Then DosarTichet = ales.Path
End Function

' EP1 Spares (v3.48): formularul tiparit ca in binder (foile vizibile, fiecare pe o pagina), cu o valoare
' scrisa intr-o celula a foii date (de ex. numarul documentului in G6, rosu). Deschis doar citire, nu se salveaza.
' v3.85 (intercompany): adauga = valoarea se scrie in dreapta textului din celula (C3 are deja textul formularului),
' doar ea cu culoarea data si ingrosata.
Public Sub FormularInPdf(ByVal caleFormular As String, ByVal dest As String, ByVal foaie As String, _
                         ByVal celula As String, ByVal valoare As String, ByVal culoare As Long, _
                         Optional ByVal adauga As Boolean = False)
    Dim wb As Workbook, ws As Worksheet
    Dim motiv As String, copie As String, vechi As String, nou As String
    Dim p As Long

    PuneSetari
    On Error GoTo Esec
    copie = CopieDeLucru(caleFormular)
    Set wb = DeschideCitire(copie)
    Set ws = FoaieSau(wb, foaie)
    With ws.Range(celula)
        If adauga Then
            If Not IsError(.Value) Then vechi = CStr(.Value)
            nou = Ep1Logica.TextC3CuFactura(vechi, valoare)
            .NumberFormat = "@"
            .Value = nou
            p = InStrRev(nou, valoare)
            If p > 0 Then
                .Characters(p, Len(valoare)).Font.Color = culoare
                .Characters(p, Len(valoare)).Font.Bold = True
            End If
        Else
            .Value = valoare
            .Font.Color = culoare
            .Font.Bold = True
        End If
    End With
    If EsteFormularChargeable(wb) Or EsteFormularJackR(wb) Then
        PregatesteFoile wb, ""
    Else
        PregatesteFoile wb, FORMULAR
    End If
    wb.ExportAsFixedFormat Type:=XL_PDF, Filename:=dest, IncludeDocProperties:=False, IgnorePrintAreas:=False, _
                           OpenAfterPublish:=False
Curata:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    RefaSetari
    Set wb = Nothing
    StergeFisier copie
    On Error GoTo 0
    If Len(motiv) > 0 Then Err.Raise ERR_CONFIG, "Binder", "Formularul nu s-a putut tipari: " & motiv
    Exit Sub
Esec:
    motiv = Err.Description
    Resume Curata                                  ' iesirea din handler: curatenia de mai sus chiar ignora erorile
End Sub

' EP1 Spares (v3.48): tabelul de produse al formularului (de la capul "Description" pana la "Grand Total",
' cu Freight / Packing), fara randurile goale, toate coloanele pe o pagina. Deschis doar citire.
Public Sub TabelInPdf(ByVal caleFormular As String, ByVal dest As String, ByVal foaie As String)
    Dim wb As Workbook, ws As Worksheet
    Dim motiv As String, copie As String, lista As String
    Dim rCap As Long, rTotal As Long, r As Long, ultim As Long
    Dim v As Variant

    PuneSetari
    On Error GoTo Esec
    copie = CopieDeLucru(caleFormular)
    Set wb = DeschideCitire(copie)
    Set ws = FoaieSau(wb, foaie)
    ultim = UltimulRand(ws)
    v = ws.Range(ws.Cells(1, 2), ws.Cells(ultim, 8)).Value          ' B..H
    For r = 1 To ultim
        If rCap = 0 And StrComp(Trim$(TextSigur(v(r, 1))), "Description", vbTextCompare) = 0 Then rCap = r
        If rCap > 0 And StrComp(Trim$(TextSigur(v(r, 6))), "Grand Total", vbTextCompare) = 0 Then
            rTotal = r
            Exit For
        End If
    Next r
    If rCap = 0 Or rTotal = 0 Then Err.Raise ERR_CONFIG, "Binder", "nu gasesc tabelul (Description ... Grand Total) in foaia " & ws.Name
    lista = Ep1Logica.RanduriGoaleTabel(v, rCap + 1, rTotal - 1)
    Application.PrintCommunication = False
    AscundeRanduri ws, lista
    PePagina ws, 0
    Application.PrintCommunication = True
    ws.Range(ws.Cells(rCap, 2), ws.Cells(rTotal, 8)).ExportAsFixedFormat Type:=XL_PDF, Filename:=dest, _
        IncludeDocProperties:=False, IgnorePrintAreas:=True, OpenAfterPublish:=False
Curata:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    RefaSetari
    Set wb = Nothing
    StergeFisier copie
    On Error GoTo 0
    If Len(motiv) > 0 Then Err.Raise ERR_CONFIG, "Binder", "Tabelul de produse nu s-a putut tipari: " & motiv
    Exit Sub
Esec:
    motiv = Err.Description
    Resume Curata                                  ' iesirea din handler: curatenia de mai sus chiar ignora erorile
End Sub

' Zona capturilor din sectiunea Text/description, pe foaia recunoscuta a formularului intercompany.
' La export sterge celelalte obiecte numai din copia de lucru.
Public Function ZonaCapturiiIntercompany(ByVal ws As Worksheet, ByVal descriere As String, _
                                         Optional ByVal curata As Boolean = False) As Range
    Dim poza As Shape, coltSus As Range, coltJos As Range
    Dim rDescriere As Long, r1 As Long, c1 As Long, r2 As Long, c2 As Long, i As Long
    Dim captura As Boolean

    If Len(descriere) = 0 Then descriere = "C30"
    rDescriere = ws.Range(descriere).Row
    For i = ws.Shapes.Count To 1 Step -1
        Set poza = ws.Shapes(i)
        captura = False
        If poza.Type = MSO_POZA And poza.Visible = -1 Then
            Set coltSus = poza.TopLeftCell
            captura = (coltSus.Row >= rDescriere)
        End If
        If captura Then
            Set coltJos = poza.BottomRightCell
            If r1 = 0 Or coltSus.Row < r1 Then r1 = coltSus.Row
            If c1 = 0 Or coltSus.Column < c1 Then c1 = coltSus.Column
            If coltJos.Row > r2 Then r2 = coltJos.Row
            If coltJos.Column > c2 Then c2 = coltJos.Column
        ElseIf curata Then
            poza.Delete
        End If
    Next i
    If r1 > 0 Then Set ZonaCapturiiIntercompany = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
End Function

' PDF cu zona capturii, fara celulele formularului. Originalul ramane intact.
Public Sub CapturaIntercompanyInPdf(ByVal caleFormular As String, ByVal dest As String, ByVal foaie As String, _
                                    ByVal descriere As String)
    Dim wb As Workbook, ws As Worksheet, zona As Range
    Dim copie As String, motiv As String

    PuneSetari
    On Error GoTo Esec
    copie = CopieDeLucru(caleFormular)
    Set wb = DeschideCitire(copie)
    Set ws = wb.Worksheets(foaie)
    Set zona = ZonaCapturiiIntercompany(ws, descriere, True)
    If zona Is Nothing Then Err.Raise ERR_CONFIG, "Binder", "Lipseste captura tabelului din Text/description."
    zona.UnMerge
    zona.Clear
    Application.PrintCommunication = False
    With ws.PageSetup
        .PrintArea = zona.Address
        .PrintTitleRows = ""
        .PrintTitleColumns = ""
        .PrintGridlines = False
        .PrintHeadings = False
        .Draft = False
        .BlackAndWhite = False
        .Orientation = XL_ORIZONTAL
        .CenterHorizontally = True
        .LeftHeader = ""
        .CenterHeader = ""
        .RightHeader = ""
        .LeftFooter = ""
        .CenterFooter = ""
        .RightFooter = ""
        .DifferentFirstPageHeaderFooter = False
        .OddAndEvenPagesHeaderFooter = False
    End With
    PePagina ws, 1
    Application.PrintCommunication = True
    ws.ExportAsFixedFormat Type:=XL_PDF, Filename:=dest, IncludeDocProperties:=False, IgnorePrintAreas:=False, _
                           OpenAfterPublish:=False
Curata:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    RefaSetari
    StergeFisier copie
    On Error GoTo 0
    If Len(motiv) > 0 Then Err.Raise ERR_CONFIG, "Binder", "Captura intercompany nu s-a putut exporta: " & motiv
    Exit Sub
Esec:
    motiv = Err.Description
    Resume Curata
End Sub

' v3.92 (instalarea automata): la prima pornire din sesiune (PORNESTE, Rulare cu poze, Pasi la 5 s, SENTRY MODE)
' scriptul Python verifica pypdf, Pillow, extract-msg si Tesseract OCR (cu engleza) si instaleaza ce lipseste: pip --user
' prin proxy-ul Windows, Tesseract pentru utilizator, fara ferestre si fara administrator. O problema e doar un rand in
' Log: rularea merge mai departe (nu merge doar ce cere pachetul lipsa). Config InstalareAutomata = NU: nimic.
' v3.93: pornit in fundal, PORNESTE nu il mai asteapta (in v3.92 Excel statea pe loc minute in sir). Doar pasii care
' cer pachetele (OCR, binder, PDF-ul facturii EP1) asteapta sfarsitul lui: AsteaptaDependinte. Cand totul e gata,
' Python scrie %LOCALAPPDATA%\RobotSAP\dependinte.ok si la deschiderile urmatoare nu se mai verifica nimic.
Public Sub InstaleazaDependinte()
    Dim fso As Object
    Dim tmp As String, motiv As String

    If Len(mDepRezultat) > 0 Then
        NoteazaDependinte                              ' inca in fundal de la un PORNESTE anterior: rezultatul, daca a venit
        Exit Sub
    End If
    If mDepGata Or mDepIncercat Then Exit Sub
    If Not Setari.CfgBoolOptional("InstalareAutomata", True) Then Exit Sub
    If BinderLogica.DependinteMarcate(TextUtf8Sigur(MarcajDependinte())) Then
        mDepGata = True                                ' instalate o data pe calculatorul asta: nicio verificare
        Exit Sub
    End If
    mDepIncercat = True
    On Error GoTo Esec
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = fso.BuildPath(fso.GetSpecialFolder(2).Path, fso.GetTempName)
    fso.CreateFolder tmp
    motiv = "Python (py) nu porneste: instaleaza Python 3 (vezi GHID)"
    CreateObject("WScript.Shell").Run "py -3 """ & ScrieScript() & """ dependinte """ & tmp & "\rezultat.txt"" instaleaza", 0, False
    mDepRezultat = tmp & "\rezultat.txt"
    mDepT0 = Cronometru()
    Jurnal.Scrie "Dependinte", "INSTALARE AUTOMATA: verific in fundal pypdf, Pillow, extract-msg si Tesseract OCR (o singura " & _
                 "data pe acest calculator); rularea merge mai departe, OCR-ul si binder-ul asteapta sfarsitul"
    Exit Sub
Esec:
    motiv = motiv & " (" & Err.Description & ")"
    On Error Resume Next
    If Len(tmp) > 0 Then StergeDosar tmp
    mDepProblema = motiv
    Jurnal.Scrie "Dependinte", BinderLogica.MesajDependinte("", motiv)
End Sub

' v3.93: inainte de Python-ul care cere pachetele: daca verificarea de la PORNESTE inca lucreaza in fundal, o asteapta,
' cu etapa pe Panou si OPRESTE activ (ERR_OPRIRE: instalarea merge mai departe in fundal). Peste DEP_LIMITA_SEC de la
' pornire o opreste; rularea merge mai departe (un pachet lipsa se vede apoi la pasul care il cere). In afara unei
' rulari (Panoul) nu tine Excel pe loc: doar noteaza rezultatul, daca a venit.
Public Sub AsteaptaDependinte(ByVal pentru As String)
    Dim progres As String, text As String, afisat As String, motiv As String

    If Not Flux.InRulare Then
        NoteazaDependinte
        Exit Sub
    End If
    Do Until NoteazaDependinte(motiv)
        PompaMesaje
        Tastatura.VerificaOprire
        Sleep 200
        progres = TextUtf8Sigur(mDepRezultat & ".stare")
        If Len(progres) = 0 Then progres = "pornesc Python"
        text = "Instalare automata (o singura data), inainte de " & pentru & ": " & progres & " (" & _
               CLng(Cronometru() - mDepT0) & " s)"
        If text <> afisat Then                       ' cel mult o data pe secunda
            afisat = text
            Interfata.Stare text
        End If
        If progres = "pornesc Python" And Cronometru() - mDepT0 > DEP_PORNIRE_SEC Then
            motiv = "Python (py -3) nu a pornit scriptul in " & DEP_PORNIRE_SEC & " s"
        ElseIf Cronometru() - mDepT0 > DEP_LIMITA_SEC Then
            motiv = "instalarea nu a terminat in " & (DEP_LIMITA_SEC \ 60) & " minute (ramas la: " & progres & ")"
        End If
    Loop
End Sub

' v3.93: un pachet s-a dovedit lipsa (OCR, mediul EP1): urmatorul PORNESTE verifica si instaleaza din nou, si in
' aceeasi sesiune (Python a sters deja dependinte.ok).
Public Sub UitaDependintele()
    Ep1.UitaMediu                                      ' v3.100: si verificarea EP1 dinainte de SAP se reface
    If Len(mDepRezultat) > 0 Then Exit Sub             ' una inca ruleaza
    mDepGata = False
    mDepIncercat = False
End Sub

' v3.93: rezultatul verificarii din fundal, daca a venit: rand in Log si starea pentru mesajul OCR. Cu motiv (timp
' depasit), opreste scriptul si noteaza motivul. -> True daca nu mai ruleaza nimic.
Private Function NoteazaDependinte(Optional ByVal motiv As String = "") As Boolean
    Dim rez As String

    If Len(mDepRezultat) > 0 Then
        If CreateObject("Scripting.FileSystemObject").FileExists(mDepRezultat) Then
            rez = CitesteRezultat(mDepRezultat)
            motiv = ""
        ElseIf Len(motiv) = 0 Then
            Exit Function                              ' inca lucreaza
        Else
            OpresteScript mDepRezultat
        End If
        mDepGata = (Len(motiv) = 0 And BinderLogica.DependinteGata(rez))
        mDepProblema = BinderLogica.ProblemaDependinte(rez, motiv)
        Jurnal.Scrie "Dependinte", BinderLogica.MesajDependinte(rez, motiv)
        StergeDosar Left$(mDepRezultat, InStrRev(mDepRezultat, "\") - 1)
        mDepRezultat = ""
    End If
    NoteazaDependinte = True
End Function

' v3.93: %LOCALAPPDATA%\RobotSAP\dependinte.ok, langa script (il scrie si il sterge Python).
Private Function MarcajDependinte() As String
    MarcajDependinte = Environ$("LOCALAPPDATA") & "\RobotSAP\dependinte.ok"
End Function

' v3.93: scriptul Python pornit fara asteptare blocanta (inainte, Excel statea "Not responding" cat lucra OCR-ul).
' Asteapta fisierul rezultat (scris de script la sfarsit, dintr-o bucata); in rulare cu PompaMesaje, deci Panoul arata
' etapa din <rezultat>.stare si OPRESTE merge. Peste limitaSec (sau fara pornire in DEP_PORNIRE_SEC) opreste scriptul si ridica
' ERR_CONFIG cu etapa la care a ramas. -> textul rezultatului.
Private Function AsteaptaPython(ByVal argumente As String, ByVal rezultat As String, ByVal limitaSec As Long, _
                                ByVal eticheta As String) As String
    Dim fso As Object
    Dim progres As String, motiv As String, afisat As String, text As String
    Dim t0 As Double
    Dim nrErr As Long

    AsteaptaDependinte eticheta                         ' Pillow si Tesseract, daca inca se instaleaza in fundal
    Set fso = CreateObject("Scripting.FileSystemObject")
    motiv = "Python (py) nu porneste: instaleaza Python si pypdf (vezi GHID)"
    On Error GoTo Esec
    CreateObject("WScript.Shell").Run "py -3 """ & ScrieScript() & """ " & argumente, 0, False
    motiv = ""
    t0 = Cronometru()
    Do While Not fso.FileExists(rezultat)
        If Flux.InRulare Then                       ' in afara rularii (Panoul) fara mesaje: niciun buton nu porneste altceva
            PompaMesaje
            Tastatura.VerificaOprire
        End If
        Sleep 200
        progres = TextUtf8Sigur(rezultat & ".stare")
        If Len(progres) = 0 Then progres = "pornesc Python"
        text = eticheta & ": " & progres & " (" & CLng(Cronometru() - t0) & " s)"
        If text <> afisat Then                      ' cel mult o data pe secunda
            afisat = text
            Interfata.Stare text
        End If
        If progres = "pornesc Python" And Cronometru() - t0 > DEP_PORNIRE_SEC Then
            motiv = eticheta & ": Python (py -3) nu a pornit scriptul in " & DEP_PORNIRE_SEC & " s"
        ElseIf Cronometru() - t0 > limitaSec Then
            motiv = eticheta & ": nu a terminat in " & limitaSec & " s (ramas la: " & progres & ")"
        End If
        If Len(motiv) > 0 Then Err.Raise ERR_CONFIG, "Binder", motiv
    Loop
    AsteaptaPython = CitesteRezultat(rezultat)
    Exit Function
Esec:
    nrErr = Err.Number
    If Len(motiv) > 0 And nrErr <> ERR_CONFIG Then              ' Run a esuat: py lipseste
        motiv = motiv & " (" & Err.Description & ")"
        nrErr = ERR_CONFIG
    Else
        motiv = Err.Description
    End If
    OpresteScript rezultat                                       ' OPRESTE sau timp depasit: scriptul nu ramane in fundal
    Err.Raise nrErr, "Binder", motiv
End Function

' v3.93: opreste scriptul Python care inca lucreaza (si Tesseract, pornit de el). Doar procesul cu PID-ul din
' <rezultat>.pid si cu binder_spares.py in linia de comanda; nimic daca rezultatul exista deja (a terminat singur).
Private Sub OpresteScript(ByVal rezultat As String)
    Dim wmi As Object, proces As Object, copil As Object
    Dim pid As String

    On Error Resume Next
    If CreateObject("Scripting.FileSystemObject").FileExists(rezultat) Then Exit Sub
    pid = Trim$(TextUtf8Sigur(rezultat & ".pid"))
    If Len(pid) = 0 Or Len(pid) > 9 Or Not IsNumeric(pid) Then Exit Sub
    Set wmi = GetObject("winmgmts:")
    For Each proces In wmi.ExecQuery("SELECT * FROM Win32_Process WHERE ProcessId = " & CLng(pid))
        If InStr(1, CStr(proces.CommandLine), "binder_spares.py", vbTextCompare) > 0 Then
            For Each copil In wmi.ExecQuery("SELECT * FROM Win32_Process WHERE ParentProcessId = " & CLng(pid))
                copil.Terminate
            Next copil
            proces.Terminate
        End If
    Next proces
End Sub

' v4.04 (SENTRY, doar citire): OCR-ul unui PDF scanat pornit in fundal, fara sa astepte: rezultatul (ca la
' CampuriCererePdf) ajunge in "rezultat". Copia PDF-ului sta in <dosarul rezultatului>\ocr. False = n-a pornit.
Public Function PornesteOcrInFundal(ByVal pdf As String, ByVal rezultat As String) As Boolean
    Dim dosar As String

    On Error GoTo Gata
    If Not NoteazaDependinte() Then Exit Function          ' Tesseract / Pillow inca se instaleaza: il face robotul
    dosar = Left$(rezultat, InStrRev(rezultat, "\")) & "ocr"
    FaDosar dosar
    FileCopy pdf, dosar & "\cerere.pdf"
    CreateObject("WScript.Shell").Run "py -3 """ & ScrieScript() & """ ocr_ep1 """ & dosar & "\cerere.pdf"" """ & rezultat & """", 0, False
    PornesteOcrInFundal = True
Gata:
End Function

' v4.04: rezultatul unui OCR pregatit ("OK<TAB>campuri..." sau "EROARE<TAB>motiv"); "" = inca nu (sau lipseste).
Public Function OcrPregatit(ByVal cale As String) As String
    Dim rez As String

    On Error GoTo Gata
    rez = CitesteRezultat(cale)
    If Left$(rez, 3) = "OK" & vbTab Then
        OcrPregatit = rez
    ElseIf Len(rez) > 0 Then
        OcrPregatit = "EROARE" & vbTab & Mid$(rez, InStr(rez & vbTab, vbTab) + 1)
    End If
Gata:
End Function

' Scriptul Python cu argumentele date (de ex. verifica "<pdf>" 1800000001); asteapta si intoarce codul de iesire.
Public Function RuleazaPython(ByVal argumente As String) As Long
    Dim script As String

    AsteaptaDependinte "PDF-urile EP1"                  ' v3.93: pypdf, daca inca se instaleaza in fundal
    script = ScrieScript()
    On Error GoTo Esec
    RuleazaPython = CreateObject("WScript.Shell").Run("py -3 """ & script & """ " & argumente, 0, True)
    Exit Function
Esec:
    Err.Raise ERR_CONFIG, "Binder", "Python (py) nu porneste: instaleaza Python si pypdf (vezi GHID). (" & Err.Description & ")"
End Function

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' Setarile Excel puse deoparte cat se deschide un formular (macro-uri oprite fortat, fara alerte).
Private Sub PuneSetari()
    mSec = Application.AutomationSecurity
    mEv = Application.EnableEvents
    mAl = Application.DisplayAlerts
    mEc = Application.ScreenUpdating
    Application.AutomationSecurity = MACRO_OPRITE
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
End Sub

Private Sub RefaSetari()
    On Error Resume Next
    Application.AutomationSecurity = mSec
    Application.EnableEvents = mEv
    Application.DisplayAlerts = mAl
    Application.ScreenUpdating = mEc
    Application.PrintCommunication = True
End Sub

' O copie a formularului in TEMP: formularul tau poate fi deschis in Excel (Workbooks.Open ti-ar da chiar
' registrul tau, pe care robotul l-ar modifica si inchide) sau poate exista deschis unul cu acelasi nume.
Private Function CopieDeLucru(ByVal cale As String) As String
    Dim dosar As String, ext As String

    dosar = Environ$("TEMP") & "\RobotSAP factura"
    FaDosar dosar
    ext = Mid$(cale, InStrRev(cale, "."))
    If InStr(ext, "\") > 0 Then ext = ".xlsx"
    CopieDeLucru = dosar & "\formular_robot_" & Format$(Now, "hhnnss") & ext
    CreateObject("Scripting.FileSystemObject").CopyFile cale, CopieDeLucru, True
End Function

Private Sub StergeFisier(ByVal cale As String)
    Dim fso As Object

    If Len(cale) = 0 Then Exit Sub
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(cale) Then fso.DeleteFile cale, True
End Sub

' Doar citire; Password: un fisier cu parola da eroare in loc sa ceara parola si sa opreasca robotul.
Private Function DeschideCitire(ByVal cale As String) As Workbook
    Set DeschideCitire = Workbooks.Open(Filename:=cale, UpdateLinks:=0, ReadOnly:=True, Password:="RobotSAP-fara-parola", _
                                        IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
End Function

' Foaia cu numele dat; altfel prima foaie vizibila.
Private Function FoaieSau(ByVal wb As Workbook, ByVal nume As String) As Worksheet
    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nume, vbTextCompare) = 0 Then
            Set FoaieSau = ws
            Exit Function
        End If
    Next ws
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            Set FoaieSau = ws
            Exit Function
        End If
    Next ws
    Set FoaieSau = wb.Worksheets(1)
End Function

Private Function TextSigur(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    TextSigur = CStr(v)
End Function

' Fiecare Excel din atasamente -> <lucru>\pdf\<baza>.pdf, tiparit de Excel cu regulile utilizatorului.
' Deschis doar citire, cu macro-urile oprite fortat; setarile Excel se pun la loc si la eroare.
' Formularele Chargeable si JackR_EP1 (indiferent de numele fisierului) se noteaza in <lucru>\formular.txt, ca
' Python sa le puna pe pagina 1 in Binder1.pdf.
Private Sub ExcelInPdf(ByVal lucru As String)
    Dim fisiere As New Collection
    Dim f As Variant, fi As Object, baza As String, motiv As String, ext As String, marcate As String
    Dim wb As Workbook
    Dim nrErr As Long

    For Each fi In CreateObject("Scripting.FileSystemObject").GetFolder(lucru & "\atasamente").Files
        ext = LCase$(Mid$(fi.Name, InStrRev(fi.Name, ".") + 1))
        If ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Then fisiere.Add fi.Name
    Next fi
    PuneSetari
    On Error GoTo Gata
    For Each f In fisiere
        PompaMesaje
        Tastatura.VerificaOprire
        baza = Left$(CStr(f), InStrRev(CStr(f), ".") - 1)
        motiv = ""
        On Error Resume Next
        Set wb = DeschideCitire(lucru & "\atasamente\" & CStr(f))   ' cu parola: eroare, se sare (rand in Log)
        If Err.Number <> 0 Then motiv = Err.Description
        Err.Clear
        If Not wb Is Nothing Then
            If EsteFormularChargeable(wb) Or EsteFormularJackR(wb) Then marcate = marcate & CStr(f) & vbLf
            PregatesteFoile wb, LCase$(CStr(f))
            wb.ExportAsFixedFormat Type:=XL_PDF, Filename:=lucru & "\pdf\" & baza & ".pdf", _
                                   IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
            If Err.Number <> 0 Then motiv = Err.Description
            Err.Clear
            wb.Close SaveChanges:=False
            Set wb = Nothing
        End If
        On Error GoTo Gata
        If Len(motiv) > 0 Then Jurnal.Scrie "Binder", "BINDER: " & CStr(f) & " nu s-a putut tipari: " & motiv
    Next f
    If Len(marcate) > 0 Then ScrieTextUtf8 lucru & "\formular.txt", marcate
Gata:
    nrErr = Err.Number
    motiv = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    RefaSetari
    On Error GoTo 0
    If Len(motiv) > 0 Then Err.Raise IIf(nrErr = ERR_OPRIRE, ERR_OPRIRE, ERR_CONFIG), "Binder", motiv
End Sub

' Regulile de pagina: formularul (Spares, Chargeable sau JackR_EP1) si checklist-ul (si cu prefix de client,
' v3.73) pe o pagina; la Chargeable zona de tiparire A1:J<ultim> (fara tabelele ascunse din P..AI); la JackR_EP1
' doar foaia completata (Invoice sau Credit; cea goala se ascunde in copia deschisa doar citire, ca sa nu adauge
' pagini goale); Mark-Up / Quote toate coloanele pe o pagina, fara randurile goale; restul foilor toate coloanele
' pe o pagina.
Private Sub PregatesteFoile(ByVal wb As Workbook, ByVal fisier As String)
    Dim ws As Worksheet
    Dim chg As Boolean, jr As Boolean
    Dim rUltim As Long

    On Error Resume Next
    chg = EsteFormularChargeable(wb)
    jr = EsteFormularJackR(wb)
    If jr Then AscundeFoiJackRGoale wb
    Application.PrintCommunication = False
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then                        ' xlSheetVisible
            If jr Then
                PePagina ws, 1
            ElseIf chg And EsteFoaieChargeable(ws) Then
                rUltim = UltimulRandZona(ws, 1, 10)
                If rUltim < 65 Then rUltim = 65
                ws.PageSetup.PrintArea = "A1:J" & rUltim
                PePagina ws, 1
            ElseIf InStr(fisier, FORMULAR) > 0 Or InStr(fisier, CHECKLIST) > 0 Then
                PePagina ws, 1
            ElseIf InStr(fisier, MARKUP) = 1 And StrComp(ws.Name, "Mark-Up", vbTextCompare) = 0 Then
                AscundeRanduri ws, BinderLogica.RanduriGoaleMarkUp(ValoriFoaie(ws), UltimulRand(ws))
                PePagina ws, 0
            ElseIf InStr(fisier, MARKUP) = 1 And StrComp(ws.Name, "Quote", vbTextCompare) = 0 Then
                AscundeRanduri ws, BinderLogica.RanduriGoaleQuote(ValoriFoaie(ws), UltimulRand(ws))
                PePagina ws, 0
            ElseIf InStr(fisier, MARKUP) <> 1 Then
                PePagina ws, 0
            End If
        End If
    Next ws
    Application.PrintCommunication = True
End Sub

Private Function EsteFormularChargeable(ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            If EsteFoaieChargeable(ws) Then
                EsteFormularChargeable = True
                Exit Function
            End If
        End If
    Next ws
End Function

' JackR_EP1 (v3.73): o foaie vizibila e "VO Invoice Request Form" (Invoice sau Credit)?
Private Function EsteFormularJackR(ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            If EsteFoaieJackR(ws) Then
                EsteFormularJackR = True
                Exit Function
            End If
        End If
    Next ws
End Function

' Foaia Invoice / Credit a formularului JackR_EP1: "Invoice Number (finance only)" sau "Credit Number (finance
' only)" si titlul "Invoice Request Form" / "Credit Request Form" in A..D.
Private Function EsteFoaieJackR(ByVal ws As Worksheet) As Boolean
    Dim v As Variant
    Dim r As Long, c As Long
    Dim areNumar As Boolean, areTitlu As Boolean
    Dim t As String

    On Error GoTo Gata
    v = ws.Range("A1:D12").Value
    For r = 1 To UBound(v, 1)
        For c = 1 To UBound(v, 2)
            t = LCase$(Trim$(TextSigur(v(r, c))))
            If t = "invoice number (finance only)" Or t = "credit number (finance only)" Then areNumar = True
            If t = "invoice request form" Or t = "credit request form" Then areTitlu = True
        Next c
    Next r
    EsteFoaieJackR = (areNumar And areTitlu)
Gata:
End Function

' JackR_EP1: foile Invoice / Credit goale se ascund (copia deschisa doar citire, nu se salveaza), daca macar una
' e completata; altfel raman toate (un formular gol nu pierde nimic din binder).
Private Sub AscundeFoiJackRGoale(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim goale As New Collection
    Dim nrCompletate As Long
    Dim x As Variant

    On Error Resume Next
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            If EsteFoaieJackR(ws) Then
                If BinderLogica.FoaieJackRCompletata(ws.Range("A1:C60").Value) Then
                    nrCompletate = nrCompletate + 1
                Else
                    goale.Add ws.Name
                End If
            End If
        End If
    Next ws
    If nrCompletate = 0 Then Exit Sub
    For Each x In goale
        Err.Clear
        wb.Worksheets(CStr(x)).Visible = XL_ASCUNSA
        If Err.Number = 0 Then
            Jurnal.Scrie "Binder", "BINDER: foaia " & CStr(x) & " (goala) nu intra in PDF"
        Else
            Jurnal.Scrie "Binder", "BINDER: foaia " & CStr(x) & " (goala) nu s-a putut ascunde (registru protejat?): intra in PDF"
        End If
    Next x
End Sub

' Foaie Invoice Request Form (Chargeable): are etichetele "Invoice Request Form" si "SAP Text:" in A..J.
Private Function EsteFoaieChargeable(ByVal ws As Worksheet) As Boolean
    Dim v As Variant
    Dim r As Long, c As Long, nR As Long
    Dim areTitlu As Boolean, areSap As Boolean
    Dim t As String

    On Error GoTo Gata
    nR = UltimulRand(ws)
    If nR < 30 Then Exit Function
    If nR > 120 Then nR = 120
    v = ws.Range(ws.Cells(1, 1), ws.Cells(nR, 10)).Value
    If Not IsArray(v) Then Exit Function
    For r = 1 To UBound(v, 1)
        For c = 1 To UBound(v, 2)
            t = LCase$(Trim$(TextSigur(v(r, c))))
            If t = "invoice request form" Then areTitlu = True
            If t = "sap text:" Then areSap = True
            If areTitlu And areSap Then
                EsteFoaieChargeable = True
                Exit Function
            End If
        Next c
    Next r
Gata:
End Function

Private Function UltimulRandZona(ByVal ws As Worksheet, ByVal c1 As Long, ByVal c2 As Long) As Long
    Dim v As Variant
    Dim r As Long, c As Long, nR As Long

    On Error GoTo Gata
    nR = UltimulRand(ws)
    If nR < 1 Then Exit Function
    If nR > 200 Then nR = 200
    v = ws.Range(ws.Cells(1, c1), ws.Cells(nR, c2)).Value
    If Not IsArray(v) Then Exit Function
    For r = UBound(v, 1) To 1 Step -1
        For c = 1 To UBound(v, 2)
            If Len(Trim$(TextSigur(v(r, c)))) > 0 Then
                UltimulRandZona = r
                Exit Function
            End If
        Next c
    Next r
Gata:
End Function

Private Sub ScrieTextUtf8(ByVal cale As String, ByVal text As String)
    Dim st As Object

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile cale, 2
    st.Close
End Sub

' inaltime 1 = toata foaia pe o pagina; 0 = toate coloanele pe o pagina, cate pagini trebuie in jos.
Private Sub PePagina(ByVal ws As Worksheet, ByVal inaltime As Long)
    On Error Resume Next
    With ws.PageSetup
        .Zoom = False
        .FitToPagesWide = 1
        If inaltime = 1 Then .FitToPagesTall = 1 Else .FitToPagesTall = False
    End With
End Sub

Private Sub AscundeRanduri(ByVal ws As Worksheet, ByVal lista As String)
    Dim r As Variant

    If Len(lista) = 0 Then Exit Sub
    On Error Resume Next
    For Each r In Split(lista, ",")
        ws.Rows(CLng(r)).Hidden = True
    Next r
    If Err.Number <> 0 Then Jurnal.Scrie "Binder", "BINDER: foaia " & ws.Name & " protejata, raman randurile goale"
End Sub

Private Function UltimulRand(ByVal ws As Worksheet) As Long
    With ws.UsedRange
        UltimulRand = .Row + .Rows.Count - 1
    End With
End Function

' Valorile foii de la A1 (tablou 2D chiar si pentru o celula).
Private Function ValoriFoaie(ByVal ws As Worksheet) As Variant
    Dim v As Variant, unu(1 To 1, 1 To 1) As Variant
    Dim c As Long

    With ws.UsedRange
        c = .Column + .Columns.Count - 1
    End With
    v = ws.Range(ws.Cells(1, 1), ws.Cells(UltimulRand(ws), c)).Value
    If Not IsArray(v) Then
        unu(1, 1) = v
        v = unu
    End If
    ValoriFoaie = v
End Function

' Scriptul Python pe disc (%LOCALAPPDATA%\RobotSAP\binder_spares.py), rescris la fiecare binder.
Private Function ScrieScript() As String
    Dim cale As String
    Dim f As Integer

    FaDosar Environ$("LOCALAPPDATA") & "\RobotSAP"
    cale = Environ$("LOCALAPPDATA") & "\RobotSAP\binder_spares.py"
    f = FreeFile
    Open cale For Output As #f
    Print #f, BinderScript.Text();
    Close #f
    ScrieScript = cale
End Function

Private Function TextUtf8(ByVal cale As String) As String
    Dim st As Object

    If Not CreateObject("Scripting.FileSystemObject").FileExists(cale) Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile cale
    TextUtf8 = st.ReadText
    st.Close
End Function

' v3.94: rezultatul unui script Python, abia scris: antivirusul il poate tine deschis o clipa (Excel il citea atunci cu
' eroare). Mai incearca pana la 2 s; "" daca fisierul nu exista; altfel eroarea ultimei citiri.
Private Function CitesteRezultat(ByVal cale As String) As String
    Dim i As Long

    If Not CreateObject("Scripting.FileSystemObject").FileExists(cale) Then Exit Function
    For i = 1 To 10
        CitesteRezultat = TextUtf8Sigur(cale)
        If Len(CitesteRezultat) > 0 Then Exit Function
        Sleep 200
    Next i
    CitesteRezultat = TextUtf8(cale)
End Function

' v3.92: fisierul de progres se poate inlocui chiar cand il citesti: atunci "" (se citeste din nou peste 200 ms).
Private Function TextUtf8Sigur(ByVal cale As String) As String
    On Error Resume Next
    TextUtf8Sigur = TextUtf8(cale)
End Function

Public Sub FaDosar(ByVal cale As String)
    Dim fso As Object
    Dim parti() As String, acum As String
    Dim i As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(cale) Then Exit Sub
    parti = Split(cale, "\")
    acum = parti(0)
    On Error Resume Next                               ' \\server\share: primele parti nu se pot crea, exista deja
    For i = 1 To UBound(parti)
        acum = acum & "\" & parti(i)
        If Len(parti(i)) > 0 Then
            If Not fso.FolderExists(acum) Then fso.CreateFolder acum
        End If
    Next i
    On Error GoTo 0
    If Not fso.FolderExists(cale) Then Err.Raise ERR_CONFIG, "Binder", "Nu pot crea dosarul " & cale
End Sub

Private Sub StergeDosar(ByVal cale As String)
    Dim fso As Object

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(cale) Then fso.DeleteFolder cale, True
End Sub
