Attribute VB_Name = "Fisier"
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
'  Fisier - de unde vine fisierul de intrare al robotului.
'
'  Doua moduri (cheia SursaFisier din Config):
'    AUTO   = cel mai nou fisier din dosarul Downloads
'    MANUAL = fisierul ales de utilizator (cheia CaleFisier)
'
'  Chei folosite din Config:
'    SursaFisier      AUTO sau MANUAL
'    CaleFisier       fisierul ales manual (in AUTO se completeaza singur)
'    DosarDownloads   gol = dosarul Downloads al utilizatorului
'    FiltruDownloads  extensii acceptate, despartite prin ;  (xlsx;xls;xlsm;csv)
'    IgnoraDownloads  fragmente de nume ignorate, despartite prin ;
'                     (ca sa nu luam din greseala exporturile robotului)
' =====================================================================

Public Const SURSA_AUTO As String = "AUTO"
Public Const SURSA_MANUAL As String = "MANUAL"

' ---------------------------------------------------------------------
'  Adevarat daca fisierul se ia automat din Downloads.
' ---------------------------------------------------------------------
Public Function SursaAutomata() As Boolean
    SursaAutomata = (UCase$(Setari.CfgOptional("SursaFisier", SURSA_AUTO)) <> SURSA_MANUAL)
End Function

' ---------------------------------------------------------------------
'  Dosarul Downloads (tine cont si de un Downloads mutat, de ex. in OneDrive).
' ---------------------------------------------------------------------
Public Function DosarDownloads() As String
    Dim d As String

    d = Setari.CfgOptional("DosarDownloads", "")
    If Len(d) = 0 Then
        On Error Resume Next
        d = CreateObject("Shell.Application").Namespace("shell:Downloads").Self.Path
        On Error GoTo 0
        If Len(d) = 0 Then d = Environ$("USERPROFILE") & "\Downloads"
    End If
    If Right$(d, 1) = "\" Then d = Left$(d, Len(d) - 1)
    DosarDownloads = d
End Function

' ---------------------------------------------------------------------
'  Cel mai nou fisier (dupa data modificarii) din Downloads.
'  Intoarce "" si explica in "motiv" daca nu gaseste nimic.
' ---------------------------------------------------------------------
Public Function UltimulDinDownloads(Optional ByRef motiv As String) As String
    Dim fso As Object, f As Object
    Dim dosar As String
    Dim filtre() As String, ignorate() As String
    Dim celMaiNou As Date
    Dim cale As String, nume As String

    motiv = ""
    dosar = DosarDownloads()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(dosar) Then
        motiv = "Dosarul Downloads nu exista: " & dosar
        Exit Function
    End If

    filtre = Split(LCase$(Setari.CfgOptional("FiltruDownloads", "xlsx;xls;xlsm;csv")), ";")
    ignorate = Split(LCase$(Setari.CfgOptional("IgnoraDownloads", "_ORDERS_;_INVOICES_")), ";")

    For Each f In fso.GetFolder(dosar).Files
        nume = LCase$(f.Name)
        If Left$(nume, 2) <> "~$" Then
            If ExtensiePermisa(nume, filtre) And Not EsteIgnorat(nume, ignorate) Then
                If f.DateLastModified > celMaiNou Then
                    celMaiNou = f.DateLastModified
                    cale = f.Path
                End If
            End If
        End If
    Next f

    If Len(cale) = 0 Then
        motiv = "Niciun fisier " & Join(filtre, " / ") & " in " & dosar
    End If
    UltimulDinDownloads = cale
End Function

' ---------------------------------------------------------------------
'  Fisierul descarcat in timpul rularii (de ex. formularul din tichet):
'  asteapta cel mult timeoutSec un fisier permis (FiltruDownloads, fara
'  IgnoraDownloads) mai nou decat "dupa", a carui marime nu se mai schimba
'  (descarcarea s-a terminat). "" la timeout.
' ---------------------------------------------------------------------
Public Function AsteaptaFisierNou(ByVal dupa As Date, ByVal timeoutSec As Double) As String
    Dim t0 As Double
    Dim cale As String, anterior As String
    Dim marime As Double, marimeAnt As Double

    t0 = Cronometru()
    marimeAnt = -1
    Do
        Tastatura.VerificaOprire
        cale = CelMaiNouDupa(dupa, marime)
        If Len(cale) > 0 Then
            If StrComp(cale, anterior, vbTextCompare) = 0 And marime = marimeAnt And marime > 0 Then
                AsteaptaFisierNou = cale
                Exit Function
            End If
            anterior = cale
            marimeAnt = marime
        End If
        If Cronometru() - t0 > timeoutSec Then Exit Function
        PompaMesaje
        Sleep 500
    Loop
End Function

' Cel mai nou fisier permis din Downloads, creat sau modificat dupa "dupa" ("" = niciunul).
Private Function CelMaiNouDupa(ByVal dupa As Date, ByRef marime As Double) As String
    Dim fso As Object, f As Object
    Dim filtre() As String, ignorate() As String
    Dim nume As String, dosar As String
    Dim d As Date, celMaiNou As Date

    On Error GoTo Gata
    dosar = DosarDownloads()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(dosar) Then Exit Function
    filtre = Split(LCase$(Setari.CfgOptional("FiltruDownloads", "xlsx;xls;xlsm;csv")), ";")
    ignorate = Split(LCase$(Setari.CfgOptional("IgnoraDownloads", "_ORDERS_;_INVOICES_")), ";")
    For Each f In fso.GetFolder(dosar).Files
        nume = LCase$(f.Name)
        If Left$(nume, 2) <> "~$" Then
            If ExtensiePermisa(nume, filtre) And Not EsteIgnorat(nume, ignorate) Then
                d = f.DateLastModified
                If f.DateCreated > d Then d = f.DateCreated
                If d >= dupa And d > celMaiNou Then
                    celMaiNou = d
                    CelMaiNouDupa = f.Path
                    marime = f.Size
                End If
            End If
        End If
    Next f
Gata:
End Function

' ---------------------------------------------------------------------
'  Fereastra standard de alegere a fisierului. "" daca s-a renuntat.
' ---------------------------------------------------------------------
Public Function AlegeFisier() As String
    Dim fd As Object
    Dim initial As String

    initial = Setari.CfgOptional("CaleFisier", "")
    If Len(initial) > 0 Then
        If Len(Dir(initial)) > 0 Then
            initial = Left$(initial, InStrRev(initial, "\"))
        Else
            initial = ""
        End If
    End If
    If Len(initial) = 0 Then initial = DosarDownloads() & "\"

    Set fd = Application.FileDialog(3)          ' msoFileDialogFilePicker
    With fd
        .Title = "Alege fisierul de intrare pentru robot"
        .AllowMultiSelect = False
        .InitialFileName = initial
        .Filters.Clear
        .Filters.Add "Fisiere Excel si CSV", "*.xlsx;*.xls;*.xlsm;*.csv"
        .Filters.Add "Cerere de facturare PDF (EP1)", "*.pdf"
        .Filters.Add "Toate fisierele", "*.*"
        If .Show = -1 Then AlegeFisier = .SelectedItems(1)
    End With
End Function

' ---------------------------------------------------------------------
'  Fisierul cu care ruleaza robotul, dupa modul ales.
'  Ridica eroare clara daca nu exista.
' ---------------------------------------------------------------------
Public Function CaleIntrare() As String
    Dim cale As String, motiv As String

    If SursaAutomata() Then
        cale = UltimulDinDownloads(motiv)
        If Len(cale) = 0 Then Err.Raise ERR_CONFIG, "Fisier", motiv
    Else
        cale = Setari.CfgOptional("CaleFisier", "")
        If Len(cale) = 0 Then
            Err.Raise ERR_CONFIG, "Fisier", "Nu ai ales niciun fisier. Apasa ""Alege fisierul"" in Panou."
        End If
    End If

    If Len(Dir(cale)) = 0 Then
        Err.Raise ERR_CONFIG, "Fisier", "Fisierul de intrare nu exista: " & cale
    End If
    CaleIntrare = cale
End Function

' ---------------------------------------------------------------------
'  Descriere pentru Panou: nume, dosar, data modificarii, marime.
' ---------------------------------------------------------------------
Public Sub Descrie(ByVal cale As String, ByRef nume As String, ByRef dosar As String, _
                   ByRef modificat As String, ByRef marime As String)
    Dim fso As Object, f As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set f = fso.GetFile(cale)
    nume = f.Name
    dosar = f.ParentFolder.Path
    modificat = Format$(f.DateLastModified, "dd.mm.yyyy hh:nn")
    If f.Size >= 1048576 Then
        marime = Format$(f.Size / 1048576, "0.0") & " MB"
    Else
        marime = Format$(f.Size / 1024, "0") & " KB"
    End If
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Function ExtensiePermisa(ByVal nume As String, ByRef filtre() As String) As Boolean
    Dim ext As String, i As Long, f As String
    Dim P As Long

    P = InStrRev(nume, ".")
    If P = 0 Then Exit Function
    ext = Mid$(nume, P + 1)

    For i = LBound(filtre) To UBound(filtre)
        f = Trim$(filtre(i))
        If Left$(f, 2) = "*." Then f = Mid$(f, 3)
        If Left$(f, 1) = "." Then f = Mid$(f, 2)
        If Len(f) > 0 Then
            If f = "*" Or f = ext Then
                ExtensiePermisa = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function EsteIgnorat(ByVal nume As String, ByRef ignorate() As String) As Boolean
    Dim i As Long, s As String

    For i = LBound(ignorate) To UBound(ignorate)
        s = Trim$(ignorate(i))
        If Len(s) > 0 Then
            If InStr(1, nume, s, vbTextCompare) > 0 Then
                EsteIgnorat = True
                Exit Function
            End If
        End If
    Next i
End Function
