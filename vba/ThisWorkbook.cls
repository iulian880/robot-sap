Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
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

' La deschidere: migreaza / repara foile (idempotent) si actualizeaza panoul.
Private Sub Workbook_Open()
    On Error GoTo Eroare
    Fereastra.RestaureazaDupaCrash          ' modul concentrare ramas pornit dupa o inchidere brusca
    Interfata.Asigura
    If Not Licenta.VerificaLicenta() Then
        Licenta.Deschide
        MsgBox Licenta.MesajBlocat(), vbExclamation, "Robot SAP - licenta"
    End If
    Exit Sub
Eroare:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "Foile nu au putut fi pregatite:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "Poti incerca ""Pregateste foile"" din Panou sau Alt+F8 -> Foi.PregatesteToate.", vbExclamation, "Robot SAP"
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = Setari.FOAIE_CONFIG Then
        ' Config modificat de mana: valorile se recitesc la urmatoarea utilizare.
        Setari.InvalideazaCache
    ElseIf Sh.Name Like Setari.PREFIX_PASI & "*" Then
        ' Pasi: Activ = DA pe randurile noi si renumerotare.
        EditorPasi.LaModificare Sh, Target
    End If
End Sub

' Fereastra si-a schimbat marimea (si la Snap din Windows, verificat cu proba v3.41): Panoul se rearanjeaza
' (Pupitru.Aranjeaza nu face nimic daca Panoul nu e foaia activa sau daca robotul ruleaza).
Private Sub Workbook_WindowResize(ByVal Wn As Window)
    Fereastra.NotaRedimensionare
    On Error Resume Next
    Pupitru.Aranjeaza
End Sub

Private Sub Workbook_WindowActivate(ByVal Wn As Window)
    Dim nume As String

    If Flux.InRulare Then Exit Sub
    On Error Resume Next
    nume = ActiveSheet.Name
    If nume <> Interfata.FOAIE_PANOU Then Exit Sub
    Fereastra.ConcentrareAplica
    Fereastra.PornesteSupraveghere
    Pupitru.Aranjeaza
End Sub

' In rulare nu se schimba nimic: Flux trece singur pe foaia de pasi (culorile pasilor) si inapoi, iar exporturile SAP
' se deschid in acest Excel; Panoul e asezat pentru zona din modul concentrare si nu se rearanjeaza cat ruleaza.
Private Sub Workbook_WindowDeactivate(ByVal Wn As Window)
    If Flux.InRulare Then Exit Sub
    Fereastra.OpresteSupraveghere
    Fereastra.ConcentrareRestaureaza
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    If Flux.InRulare Then Exit Sub
    If Sh.Name <> Interfata.FOAIE_PANOU Then Exit Sub
    Fereastra.OpresteSupraveghere
    Fereastra.ConcentrareRestaureaza
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Sentry.OpresteLaInchidere                   ' v3.80: un OnTime ramas ar redeschide registrul
    Fereastra.OpresteSupraveghere
    Fereastra.ConcentrareRestaureaza
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Flux.InRulare Then Exit Sub
    If Sh.Name = Interfata.FOAIE_PANOU Then
        Fereastra.ConcentrareAplica             ' inainte de aranjare: schimba zona vizibila
        Fereastra.PornesteSupraveghere
        Interfata.ActualizeazaSigur
    ElseIf Sh.Name = Foi.FOAIE_REZ Then
        Foi.ActualizeazaRezumatSigur
    End If
End Sub
