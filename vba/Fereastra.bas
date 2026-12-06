Attribute VB_Name = "Fereastra"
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
'  Fereastra - masurarea zonei vizibile a foii (pentru Panoul care se
'  rearanjeaza dupa marimea ferestrei), proba "Masoara fereastra"
'  (v3.41: scrie in Log ce vede Excel) si modul concentrare (v3.42:
'  cat esti pe Panou, ribbon strans si fara bara de formule, cu
'  restaurare la plecare, la inchidere si dupa un crash).
' =====================================================================

Private Const LOGPIXELSX As Long = 88
Private Const PAS_JURNAL As String = "MASOARA FEREASTRA"
Private Const MENIU_PROBA As String = "RobotSAP_Proba"
Private Const CHEIE_CONCENTRARE As String = "Concentrare"
' Ribbon-ul strans (doar filele) e mai jos de atat; proba v3.41 pe laptopul utilizatorului: strans 78 pt, intins 178 pt.
Private Const PRAG_RIBBON_STRANS As Double = 120
Private Const MACRO_VERIFICA As String = "Fereastra.VerificaMarime"

Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long

Private mRedimensionari As Long
Private mConcentrare As Boolean     ' modul concentrare e aplicat acum
Private mRibbonStrans As Boolean    ' ribbon-ul era deja strans inainte (copia din registru e cea folosita)
Private mBaraFormule As Boolean     ' bara de formule era vizibila inainte (idem)
Private mSupraveghere As Boolean    ' verificarea marimii la 1 s e pornita
Private mUrmatoarea As Date         ' cand e programata urmatoarea verificare (Application.OnTime)

' Zona vizibila a foii active, in puncte la zoom 100%. Singurul loc unde se masoara fereastra:
' daca proba arata ca alta masura e mai buna (de ex. VisibleRange), se schimba doar aici.
Public Function ZonaVizibila(ByRef latPt As Long, ByRef inaltPt As Long) As Boolean
    Dim w As Object
    Dim zoom As Double

    On Error GoTo Gata
    Set w = ActiveWindow
    If w Is Nothing Then Exit Function
    zoom = CDbl(w.Zoom)
    If zoom <= 0 Then Exit Function
    latPt = CLng(w.UsableWidth * 100 / zoom)
    inaltPt = CLng(w.UsableHeight * 100 / zoom)
    ZonaVizibila = (latPt > 0 And inaltPt > 0)
Gata:
End Function

' =====================================================================
'  Modul concentrare (Config: ModConcentrare, butonul din bara Panoului)
' =====================================================================
Public Function ConcentrareActiva() As Boolean
    ConcentrareActiva = mConcentrare
End Function

' Pe Panou, cu ModConcentrare = DA: strange ribbon-ul (raman filele) si ascunde bara de formule. Ce era inainte
' se retine si in registru, ca o inchidere brusca a Excel sa poata fi reparata la urmatoarea deschidere.
Public Sub ConcentrareAplica()
    Dim v As String

    On Error GoTo Gata
    If Not Setari.CfgBoolOptional("ModConcentrare", False) Then Exit Sub
    ' starea de dinainte se masoara o singura data; daca registrul o are deja (modul aplicat si nerestaurat, de ex.
    ' dupa o resetare VBA), ramane cea de acolo: acum ribbon-ul e deja strans si bara deja ascunsa
    v = GetSetting("RobotSAP", CHEIE_CONCENTRARE, "Restaureaza", "")
    If Len(v) = 0 Then
        mRibbonStrans = (InaltimeRibbon() < PRAG_RIBBON_STRANS)
        mBaraFormule = Application.DisplayFormulaBar
        SaveSetting "RobotSAP", CHEIE_CONCENTRARE, "Restaureaza", "1|" & IIf(mRibbonStrans, "1", "0") & "|" & IIf(mBaraFormule, "1", "0")
    End If
    mConcentrare = True
    If InaltimeRibbon() >= PRAG_RIBBON_STRANS Then Application.CommandBars.ExecuteMso "MinimizeRibbon"
    If Application.DisplayFormulaBar Then Application.DisplayFormulaBar = False
Gata:
End Sub

' Pune la loc exact ce a schimbat ConcentrareAplica (la plecarea de pe Panou, la inchidere, la oprirea modului).
Public Sub ConcentrareRestaureaza()
    Dim v As String
    Dim p As Variant

    On Error Resume Next
    mConcentrare = False
    ' din registru, nu din variabilele modulului: le pierde o resetare VBA, registrul nu
    v = GetSetting("RobotSAP", CHEIE_CONCENTRARE, "Restaureaza", "")
    If Len(v) = 0 Then Exit Sub
    p = Split(v, "|")
    If UBound(p) >= 2 Then
        If p(1) = "0" And InaltimeRibbon() < PRAG_RIBBON_STRANS Then Application.CommandBars.ExecuteMso "MinimizeRibbon"
        If p(2) = "1" Then Application.DisplayFormulaBar = True
    End If
    DeleteSetting "RobotSAP", CHEIE_CONCENTRARE
End Sub

' La deschidere: daca Excel s-a inchis brusc cat era pornit modul, ribbon-ul si bara de formule revin acum.
Public Sub RestaureazaDupaCrash()
    ConcentrareRestaureaza
End Sub

' =====================================================================
'  Verificarea marimii la 1 s: proba v3.41 a aratat ca la Snap pe un
'  sfert (Win + sus) Excel nu trimite Workbook_WindowResize. Cat Panoul
'  e foaia activa, o verificare la o secunda il rearanjeaza cand s-a
'  schimbat marimea (masoara doar fereastra; in rulare nu face nimic).
' =====================================================================
Public Sub PornesteSupraveghere()
    If mSupraveghere Then Exit Sub
    mSupraveghere = True
    ProgrameazaVerificarea
End Sub

' La plecarea de pe Panou si la inchidere: un macro programat ar face Excel sa redeschida fisierul ca sa-l ruleze.
Public Sub OpresteSupraveghere()
    mSupraveghere = False
    On Error Resume Next
    If mUrmatoarea > 0 Then Application.OnTime mUrmatoarea, NumeMacroVerifica(), , False
    mUrmatoarea = 0
End Sub

Public Sub VerificaMarime()
    mUrmatoarea = 0
    If Not mSupraveghere Then Exit Sub
    On Error Resume Next
    If Not Flux.InRulare Then Pupitru.AranjeazaDacaMarimea
    ProgrameazaVerificarea
End Sub

Private Sub ProgrameazaVerificarea()
    On Error Resume Next
    mUrmatoarea = Now + TimeSerial(0, 0, 1)
    Application.OnTime mUrmatoarea, NumeMacroVerifica()
End Sub

Private Function NumeMacroVerifica() As String
    NumeMacroVerifica = "'" & ThisWorkbook.Name & "'!" & MACRO_VERIFICA
End Function

' Workbook_WindowResize: numaram evenimentele, ca proba sa arate daca Snap-ul din Windows le declanseaza.
Public Sub NotaRedimensionare()
    mRedimensionari = mRedimensionari + 1
End Sub

Public Function Redimensionari() As Long
    Redimensionari = mRedimensionari
End Function

' Butonul "Masoara fereastra": un rand cu masuratorile, apoi trei verificari (meniu, ribbon, registru).
Public Sub MasoaraFereastra()
    Dim t As String
    Dim w As Object
    Dim dpi As Long
    Dim hdc As LongPtr

    On Error Resume Next
    Set w = ActiveWindow
    hdc = WinAPI.GetDC(0)
    If hdc <> 0 Then
        dpi = GetDeviceCaps(hdc, LOGPIXELSX)
        WinAPI.ReleaseDC 0, hdc
    End If

    t = "Excel " & Application.Version & " | DPI " & dpi
    If dpi > 0 Then t = t & " (" & (dpi * 100 \ 96) & "%)"
    If Not w Is Nothing Then
        t = t & " | fereastra " & Nr(w.Width) & "x" & Nr(w.Height) & " pt" & _
            " | usable " & Nr(w.UsableWidth) & "x" & Nr(w.UsableHeight) & " pt" & _
            " | zoom " & w.Zoom & _
            " | visible " & w.VisibleRange.Address(False, False) & " = " & _
            Nr(w.VisibleRange.Width) & "x" & Nr(w.VisibleRange.Height) & " pt"
    End If
    t = t & " | ribbon " & Nr(InaltimeRibbon()) & " pt" & _
        " | bara formule " & IIf(Application.DisplayFormulaBar, "DA", "NU") & _
        " | redimensionari " & mRedimensionari & _
        " | foaia " & ActiveSheet.Name
    mRedimensionari = 0

    Jurnal.Scrie PAS_JURNAL, t
    Jurnal.Scrie PAS_JURNAL, "meniu: " & ProbaMeniu()
    Jurnal.Scrie PAS_JURNAL, "ribbon: " & ProbaRibbon()
    Jurnal.Scrie PAS_JURNAL, "registru: " & ProbaRegistru()
    MsgBox "Am scris masuratoarea in Log.", vbInformation, "Robot SAP"
End Sub

' Un meniu pop-up nativ cu un singur rand inofensiv (Panoul nou isi face meniurile asa).
Private Function ProbaMeniu() As String
    Dim cb As Object

    StergeMeniuProba
    On Error GoTo Eroare
    Set cb = Application.CommandBars.Add(Name:=MENIU_PROBA, Position:=msoBarPopup, Temporary:=True)
    cb.Controls.Add(Type:=msoControlButton).Caption = "Proba - inchide meniul"
    cb.ShowPopup
    StergeMeniuProba
    ProbaMeniu = "OK"
    Exit Function
Eroare:
    ProbaMeniu = "EROARE " & Err.Description
    StergeMeniuProba
End Function

Private Sub StergeMeniuProba()
    On Error Resume Next
    Application.CommandBars(MENIU_PROBA).Delete
End Sub

' Strange si desface imediat ribbon-ul (modul concentrare il va strange cat esti pe Panou).
Private Function ProbaRibbon() As String
    Dim h0 As Double, h1 As Double, h2 As Double

    On Error GoTo Eroare
    h0 = InaltimeRibbon()
    Application.CommandBars.ExecuteMso "MinimizeRibbon"
    DoEvents
    h1 = InaltimeRibbon()
    Application.CommandBars.ExecuteMso "MinimizeRibbon"
    DoEvents
    h2 = InaltimeRibbon()
    ProbaRibbon = "OK inainte " & Nr(h0) & " / strans " & Nr(h1) & " / dupa " & Nr(h2) & " pt"
    Exit Function
Eroare:
    ProbaRibbon = "EROARE " & Err.Description
End Function

' Scrie, citeste si sterge o cheie in registru (restaurarea modului concentrare dupa un crash o va folosi).
Private Function ProbaRegistru() As String
    Dim v As String

    On Error GoTo Eroare
    SaveSetting "RobotSAP", "Proba", "Cheie", "1"
    v = GetSetting("RobotSAP", "Proba", "Cheie", "")
    DeleteSetting "RobotSAP", "Proba"
    If v = "1" Then
        ProbaRegistru = "OK"
    Else
        ProbaRegistru = "EROARE am citit """ & v & """"
    End If
    Exit Function
Eroare:
    ProbaRegistru = "EROARE " & Err.Description
End Function

Private Function InaltimeRibbon() As Double
    On Error Resume Next
    InaltimeRibbon = Application.CommandBars("Ribbon").Height
End Function

' Numar cu punct zecimal, oricare ar fi setarile regionale.
Private Function Nr(ByVal x As Double) As String
    Nr = Replace(Format$(x, "0.0"), ",", ".")
End Function
