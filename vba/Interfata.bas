Attribute VB_Name = "Interfata"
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
'  Interfata - comenzile Panoului (foaia "Panou") si ce afiseaza el.
'
'  Panoul reflecta setarile din Config: sistemul activ (S4, PT...),
'  sursa fisierului, Test/Real, confirmarea facturilor, pasul de oprire
'  si blocurile de pasi care ruleaza. Arata starea robotului in timp real.
'
'  Desenul, asezarea dupa marimea ferestrei si culorile sunt in Pupitru
'  (v3.42); aici se calculeaza valorile (scrise pe foaia PanouDate prin
'  Pupitru.Seteaza) si raspund butoanele. Ce sistem / bloc reprezinta o
'  forma pp_sys_i / pp_blk_i este scris in AlternativeText-ul ei.
' =====================================================================

Public Const FOAIE_PANOU As String = "Panou"

Private mInActualizare As Boolean
Private mInceput As Boolean         ' rularea a trecut de confirmari (InceputRulare)
Private mOprireVoita As Long        ' pasul la care Testul s-a oprit voit (STOP TEST): starea "Test oprit"
Private mVechi As Variant           ' starea de dinainte de PORNESTE (stare, pas, total, blocuri, durata)
Private mCheieSistemAuto As String  ' fisierul (cale|data|marime) dupa care Panoul a ales ultima data sistemul

' =====================================================================
'  Pornire: se apeleaza la deschiderea fisierului (ThisWorkbook).
'  Migreaza / repara foile, deseneaza Panoul daca lipseste, il actualizeaza.
' =====================================================================
Public Sub Asigura()
    Dim ws As Worksheet
    Dim eraSalvat As Boolean, construit As Boolean, ev As Boolean
    Dim stare As String

    eraSalvat = ThisWorkbook.Saved
    Application.ScreenUpdating = False

    If Setari.AsiguraConfig() Then construit = True
    If Foi.AsiguraFoi() Then construit = True

    Set ws = FoaiePanou()
    If Not Pupitru.Desenat() Then
        Pupitru.Deseneaza
        construit = True
    End If
    ' starea ramasa in fisier: goala = Pregatit; "ruleaza" = Excel s-a inchis in timpul rularii
    stare = LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE)))
    If Len(stare) = 0 Then
        Pupitru.Seteaza Pupitru.PD_STARE, "pregatit"
    ElseIf stare = "ruleaza" Then
        Pupitru.Seteaza Pupitru.PD_STARE, "oprit"
        Pupitru.Seteaza Pupitru.PD_DETALIU, "Rularea de dinainte s-a intrerupt (Excel s-a inchis in timpul ei)."
    End If

    ev = Application.EnableEvents
    Application.EnableEvents = False          ' fara Workbook_SheetActivate: actualizez o data, mai jos
    ws.Activate
    ws.Range("A1").Select
    Application.EnableEvents = ev
    Fereastra.ConcentrareAplica               ' modul concentrare, daca e pornit (inainte de aranjare)
    Fereastra.PornesteSupraveghere            ' rearanjarea si cand Excel nu trimite WindowResize
    Actualizeaza
    Application.ScreenUpdating = True
    ' Daca nu am construit nimic nou, nu cer salvarea doar pentru actualizarea starii.
    If eraSalvat And Not construit Then ThisWorkbook.Saved = True
End Sub

' Reface panoul de la zero (daca cineva a sters ceva din el).
Public Sub RefaPanou()
    Dim ecran As Boolean, ev As Boolean

    If Flux.InRulare Then Exit Sub
    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Pupitru.Deseneaza
    ev = Application.EnableEvents
    Application.EnableEvents = False
    FoaiePanou().Activate
    Application.EnableEvents = ev
    Actualizeaza
    Application.ScreenUpdating = ecran
End Sub

' =====================================================================
'  Actualizeaza: valorile Panoului (fisierul, cifrele, Atentie, ultima
'  rulare) pe foaia PanouDate, apoi redarea si, in afara rularii,
'  asezarea dupa fereastra.
' =====================================================================
Public Sub Actualizeaza()
    Dim auto As Boolean, tichete As Boolean, ecran As Boolean
    Dim cale As String, motiv As String, descr As String

    If mInActualizare Then Exit Sub
    mInActualizare = True

    On Error GoTo Eroare
    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Setari.InvalideazaCache
    Application.EnableEvents = False

    tichete = EditorPasi.ModTichete()
    auto = Fisier.SursaAutomata()
    ' fisierul de intrare (pe Tichete: cel descarcat de rulare)
    If tichete Then
        cale = Flux.FisierDescarcat()
    ElseIf auto Then
        cale = Fisier.UltimulDinDownloads(motiv)
    Else
        cale = Setari.CfgOptional("CaleFisier", "")
        If Len(cale) = 0 Then motiv = "Nu ai ales inca un fisier. Apasa ""Alege...""."
    End If
    ' sistemul il alege fisierul: la un fisier nou (ales de mana sau cel mai nou din Downloads)
    ' Panoul trece singur pe sistemul lui (de ex. template PT -> PT), ca la PORNESTE
    If Not tichete And Not Flux.InRulare Then SistemDupaFisierNou cale

    If tichete Then
        ' formularul descarcat de rulare (reimprospatat imediat dupa descarcare)
        AfiseazaFisierTichet cale
    Else
        AfiseazaFisier cale, motiv, auto
    End If
    If Not Flux.InRulare Then EtichetaPasCuPas False      ' secundele din Config (DebugPauzaSec)
    Statistici cale, tichete
    If Not Flux.InRulare Then CompleteazaPasOprit

    Pupitru.Reda
    Application.EnableEvents = True
    If Not Flux.InRulare Then Pupitru.Aranjeaza
    Application.ScreenUpdating = ecran
    mInActualizare = False
    Exit Sub

Eroare:
    descr = Err.Description
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    mInActualizare = False
    ' in rulare nicio fereastra: SAP ar pierde tastele
    If Not Flux.InRulare Then MsgBox "Nu am putut actualiza panoul:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

' La un fisier de intrare nou (alt fisier ales, sau alt fisier cel mai nou in Downloads), Panoul trece
' pe sistemul cu care ar rula (Flux.SistemPentruFisier): template PT -> PT, fisier de incarcare -> S4.
' Pentru acelasi fisier nu mai schimba nimic: un click pe alt sistem (ca sa-i vezi pasii) ramane.
Private Sub SistemDupaFisierNou(ByVal cale As String)
    Dim cheie As String, sistem As String

    On Error GoTo Gata
    If Len(cale) = 0 Then Exit Sub
    If Len(Dir(cale)) = 0 Then Exit Sub
    cheie = LCase$(cale) & "|" & CStr(FileDateTime(cale)) & "|" & CStr(FileLen(cale))
    If cheie = mCheieSistemAuto Then Exit Sub
    mCheieSistemAuto = cheie
    sistem = Flux.SistemPentruFisier(cale)
    If Len(sistem) = 0 Then Exit Sub
    If StrComp(sistem, Setari.ProfilActiv(), vbTextCompare) = 0 And Not Setari.ProfilGol() Then Exit Sub
    Setari.CfgSet "SistemActiv", sistem
    Setari.InvalideazaCache
Gata:
End Sub

' Dupa o oprire fara pasul cunoscut (de ex. dupa redeschiderea fisierului): pasul marcat OPRIT pe foaia de pasi.
Private Sub CompleteazaPasOprit()
    Dim n As Long

    On Error Resume Next
    If LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))) <> "oprit" Then Exit Sub
    If CLng(Val(CStr(Pupitru.Valoare(Pupitru.PD_PAS_OPRIT)))) > 0 Then Exit Sub
    n = EditorPasi.PasOprit(Setari.FoaiePasiActiva())
    If n > 0 Then Pupitru.Seteaza Pupitru.PD_PAS_OPRIT, n
End Sub

' Varianta care nu deranjeaza niciodata (pentru sfarsitul unei rulari).
Public Sub ActualizeazaSigur()
    On Error Resume Next
    Actualizeaza
End Sub

' ---------------------------------------------------------------------
'  Starea robotului, afisata in Panou (randul de detaliu) si in bara de
'  stare Excel. Fara Activate / Select / dialoguri: se cheama in rulare.
' ---------------------------------------------------------------------
Public Sub Stare(ByVal text As String)
    On Error Resume Next
    Application.StatusBar = "Robot SAP: " & text
    Pupitru.Seteaza Pupitru.PD_DETALIU, text
    Pupitru.RedaStare
End Sub

' Sfarsitul unei rulari (sau al unei inregistrari / probe). Starea Panoului se schimba doar dupa o rulare
' (stare_cod = ruleaza); altfel ramane si se schimba doar randul de detaliu.
Public Sub StareFinala(ByVal text As String, ByVal reusit As Boolean, Optional ByVal nrPas As Long = 0)
    Dim start As Variant

    On Error Resume Next
    Application.StatusBar = False
    Pupitru.Seteaza Pupitru.PD_DETALIU, IIf(reusit, Sym(10004), Sym(10006)) & text
    If LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))) <> "ruleaza" Then
        Pupitru.Reda
        Exit Sub
    End If
    If Not mInceput Then
        ' anulata inainte de pornire: Panoul revine unde era
        RevinoLaStareaDeDinainte
    Else
        If reusit Then
            Pupitru.Seteaza Pupitru.PD_STARE, IIf(mOprireVoita > 0, "stoptest", "gata")
        Else
            Pupitru.Seteaza Pupitru.PD_STARE, "oprit"
            Pupitru.Seteaza Pupitru.PD_PAS_OPRIT, nrPas
        End If
        start = Pupitru.Valoare(Pupitru.PD_START)
        If IsDate(start) Then Pupitru.Seteaza Pupitru.PD_DURATA, DateDiff("s", CDate(start), Now)
        Pupitru.Seteaza Pupitru.PD_ULTIMA, Now
    End If
    mInceput = False
    mOprireVoita = 0
    Pupitru.Reda
    Pupitru.Aranjeaza True                      ' rularea s-a terminat: Flux a pus deja mRuleaza = False
End Sub

' ---------------------------------------------------------------------
'  Rularea pe Panou (v3.42): inainte de pornire Panoul se aseaza o data
'  pe "Ruleaza"; apoi inceputul, progresul pe pas si asteptarile schimba
'  doar textele si bara (Pupitru.RedaStare).
' ---------------------------------------------------------------------

' Inainte de PORNESTE / Continua (robotul nu ruleaza inca). Cat ruleaza nu se mai muta nimic pe Panou.
Private Sub PregatesteRulare()
    On Error Resume Next
    mInceput = False
    mOprireVoita = 0
    mVechi = Array(LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))), Pupitru.Valoare(Pupitru.PD_PAS), _
                   Pupitru.Valoare(Pupitru.PD_TOTAL), CStr(Pupitru.Valoare(Pupitru.PD_BLOCURI_PASI)), _
                   Pupitru.Valoare(Pupitru.PD_DURATA))
    Pupitru.Seteaza Pupitru.PD_STARE, "ruleaza"
    Pupitru.Seteaza Pupitru.PD_CFG, "strans"
    Pupitru.Seteaza Pupitru.PD_DETALIU, "Pornesc..."
    Pupitru.Seteaza Pupitru.PD_PAS, 0
    Pupitru.Seteaza Pupitru.PD_TOTAL, 0
    Pupitru.Seteaza Pupitru.PD_BLOCURI_PASI, ""
    Pupitru.Seteaza Pupitru.PD_START, Now
    Pupitru.Aranjeaza True
    Pupitru.RedaStare
End Sub

Private Sub RevinoLaStareaDeDinainte()
    Dim stare As String

    stare = "pregatit"
    If IsArray(mVechi) Then
        If Len(mVechi(0)) > 0 And mVechi(0) <> "ruleaza" Then stare = mVechi(0)
        Pupitru.Seteaza Pupitru.PD_PAS, mVechi(1)
        Pupitru.Seteaza Pupitru.PD_TOTAL, mVechi(2)
        Pupitru.Seteaza Pupitru.PD_BLOCURI_PASI, mVechi(3)
        Pupitru.Seteaza Pupitru.PD_DURATA, mVechi(4)
    End If
    Pupitru.Seteaza Pupitru.PD_STARE, stare
End Sub

' Rularea a trecut de confirmari: blocul fiecarui pas de rulat (unite cu vbLf) si totalul. Dupa formularul
' din tichet (alt sistem): primii pastreazaPrimii pasi raman, urmeaza pasii noului sistem.
Public Sub InceputRulare(ByVal blocuriPePasi As String, ByVal total As Long, Optional ByVal pastreazaPrimii As Long = 0)
    Dim vechi As Variant
    Dim primii As String
    Dim i As Long

    On Error Resume Next
    If pastreazaPrimii > 0 Then
        vechi = Split(CStr(Pupitru.Valoare(Pupitru.PD_BLOCURI_PASI)), vbLf)
        For i = 0 To pastreazaPrimii - 1
            If i > 0 Then primii = primii & vbLf
            If i <= UBound(vechi) Then primii = primii & vechi(i)
        Next i
        If Len(blocuriPePasi) > 0 Then
            blocuriPePasi = primii & vbLf & blocuriPePasi
        Else
            blocuriPePasi = primii
        End If
    Else
        mInceput = True
        mOprireVoita = 0
        Pupitru.Seteaza Pupitru.PD_START, Now
        Pupitru.Seteaza Pupitru.PD_PAS, 0
        Pupitru.Seteaza Pupitru.PD_PAS_OPRIT, 0
        Pupitru.Seteaza Pupitru.PD_DURATA, ""
    End If
    Pupitru.Seteaza Pupitru.PD_BLOCURI_PASI, blocuriPePasi
    Pupitru.Seteaza Pupitru.PD_TOTAL, total
    Pupitru.Seteaza Pupitru.PD_STARE, "ruleaza"
    Pupitru.RedaStare
End Sub

' Pasul k din total a inceput: o singura actualizare pe pas (detaliu = ce face: actiunea, valoarea, fereastra).
Public Sub Progres(ByVal k As Long, ByVal total As Long, Optional ByVal detaliu As String = "")
    On Error Resume Next
    Pupitru.Seteaza Pupitru.PD_PAS, k
    Pupitru.Seteaza Pupitru.PD_TOTAL, total
    If Len(detaliu) > 0 Then
        Pupitru.Seteaza Pupitru.PD_DETALIU, detaliu
        Application.StatusBar = "Robot SAP: pasul " & k & " din " & total & ":  " & detaliu
    End If
    Pupitru.RedaStare
End Sub

' SapNavigare.AsteaptaFereastra, cel mult o data pe secunda: ce fereastra asteapta robotul si de cat timp.
Public Sub Asteptare(ByVal titlu As String, ByVal secunde As Long, ByVal maxSecunde As Long)
    Dim t As String

    On Error Resume Next
    If Not Flux.InRulare Or secunde < 2 Then Exit Sub
    t = "astept " & IIf(Len(titlu) > 0, """" & titlu & """", "fereastra") & " " & ChrW(183) & " " & secunde & " s"
    If maxSecunde > 0 Then t = t & " din " & maxSecunde
    Pupitru.Seteaza Pupitru.PD_DETALIU, t
    Pupitru.RedaStare
End Sub

' Testul s-a oprit voit, inaintea pasului care creeaza documente (STOP TEST): la sfarsit, "Test oprit".
Public Sub MarcheazaOprireVoita(ByVal nrPas As Long)
    mOprireVoita = nrPas
End Sub

' =====================================================================
'  Butoanele din Panou (OnAction)
' =====================================================================
Public Sub AlegeSistem()
    Dim nume As String

    nume = ValoareButonApasat()
    If Len(nume) = 0 Then Exit Sub
    If StrComp(nume, Setari.ProfilActiv(), vbTextCompare) <> 0 Or Setari.ProfilGol() Then
        Setari.CfgSet "SistemActiv", nume
    End If
    Actualizeaza
End Sub

' "Alte sisteme...": alegere dintr-o lista numerotata (cand sunt peste 8).
Public Sub AlegeSistemDinLista()
    Dim p As Variant
    Dim lista As String, r As String
    Dim i As Long
    Dim nume() As String

    ReDim nume(1 To Setari.Profile().Count)
    For Each p In Setari.Profile()
        i = i + 1
        nume(i) = CStr(p)
        lista = lista & i & " - " & p & IIf(StrComp(CStr(p), Setari.ProfilActiv(), vbTextCompare) = 0, "   (activ)", "") & vbCrLf
    Next p
    r = Trim$(InputBox("Alege sistemul (scrie numarul):" & vbCrLf & vbCrLf & lista, "Robot SAP - sistem", ""))
    If Len(r) = 0 Then Exit Sub
    If Not IsNumeric(r) Then Exit Sub
    If CLng(r) < 1 Or CLng(r) > UBound(nume) Then Exit Sub
    Setari.CfgSet "SistemActiv", nume(CLng(r))
    Actualizeaza
End Sub

Public Sub ProfilNou()
    Dim nume As String, sursa As String, motiv As String, sid As String, titlu As String, mesajSid As String

    sursa = Setari.ProfilActiv()
    nume = Trim$(InputBox("Numele noului sistem (litere, cifre sau _, fara spatii), de ex. R3_TEST." & vbCrLf & vbCrLf & _
                          "Il creez copiind setarile si pasii sistemului activ (" & sursa & "). " & _
                          "Apoi modifici in Config coloana lui si foaia Pasi_<nume>.", "Robot SAP - sistem nou", ""))
    If Len(nume) = 0 Then Exit Sub
    motiv = Setari.NumeProfilInvalid(nume)
    If Len(motiv) > 0 Then
        MsgBox motiv, vbExclamation, "Robot SAP"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Setari.ProfilNou nume, sursa
    ' SID-ul nu se mosteneste: e al ferestrei SAP deschise care nu e a altui sistem, sau gol
    sid = SapNavigare.SidLiber(nume, titlu)
    If Len(sid) > 0 And StrComp(sid, Setari.ValoarePentruProfil("SapTitluContine", sursa), vbTextCompare) <> 0 Then
        Setari.CfgSetPentruProfil "SapTitluContine", nume, sid
        mesajSid = "SapTitluContine = " & sid & " (din fereastra SAP deschisa: " & titlu & ")."
    Else
        Setari.CfgSetPentruProfil "SapTitluContine", nume, ""
        mesajSid = "Completeaza SapTitluContine = SID-ul sistemului (din titlul ferestrei SAP, de ex. PPT in 'PPT(1)/011 ...')."
    End If
    EditorPasi.CopiazaPentruProfil sursa, nume
    Setari.CfgSet "SistemActiv", nume
    Actualizeaza
    FoaiePanou().Activate
    Application.ScreenUpdating = True
    MsgBox "Am creat sistemul " & nume & " (copie a lui " & sursa & ") si l-am facut activ." & vbCrLf & _
           mesajSid & vbCrLf & vbCrLf & _
           "Urmeaza:" & vbCrLf & _
           "  1. Config: coloana " & nume & " (verifica SapTitluContine)." & vbCrLf & _
           "  2. Foaia " & Setari.NumeFoaiePasi(nume) & ": pasii care difera (sau Invata sistem nou).", vbInformation, "Robot SAP"
End Sub

Public Sub ComutaBloc()
    Dim bloc As String

    bloc = ValoareButonApasat()
    If Len(bloc) = 0 Then Exit Sub
    ' blocurile de tichete (de ex. Tichet) urmeaza modul: click = schimba modul
    If EditorPasi.InLista(bloc, EditorPasi.BlocuriTichetSistem(Setari.ProfilActiv())) Then
        If EditorPasi.ModTichete() Then ModFisiere Else ModTichete
        Exit Sub
    End If
    Setari.CfgSet "BlocuriSarite", EditorPasi.ComutaInLista(bloc, Setari.CfgOptional("BlocuriSarite", ""))
    Actualizeaza
End Sub

' "Process tickets mode": robotul ia formularul din primul tichet (blocurile de tichete, de ex.
' Tichet) si apoi face SAP; sistemul SAP il alege formularul descarcat.
Public Sub ModTichete()
    Dim p As Variant, gasit As String

    Setari.CfgSet "ModProcesare", "TICHETE"
    If Len(EditorPasi.BlocuriTichetSistem(Setari.ProfilActiv())) = 0 Then
        For Each p In Setari.Profile()
            If Len(EditorPasi.BlocuriTichetSistem(CStr(p))) > 0 Then
                gasit = CStr(p)
                Exit For
            End If
        Next p
        If Len(gasit) > 0 Then Setari.CfgSet "SistemActiv", gasit
    End If
    Actualizeaza
End Sub

' "Process files mode": fara tichete; SAP porneste pe fisierul de intrare (Downloads sau ales).
Public Sub ModFisiere()
    Setari.CfgSet "ModProcesare", "FISIERE"
    Actualizeaza
End Sub

Public Sub SursaAuto()
    If FisierDinTichet() Then Exit Sub
    Setari.CfgSet "SursaFisier", Fisier.SURSA_AUTO
    Actualizeaza
End Sub

Public Sub SursaManual()
    If FisierDinTichet() Then Exit Sub
    Setari.CfgSet "SursaFisier", Fisier.SURSA_MANUAL
    If Len(Setari.CfgOptional("CaleFisier", "")) = 0 Then
        AlegeFisier
    Else
        Actualizeaza
    End If
End Sub

Public Sub AlegeFisier()
    Dim cale As String

    If FisierDinTichet() Then Exit Sub
    cale = Fisier.AlegeFisier()
    If Len(cale) > 0 Then
        Setari.CfgSet "CaleFisier", cale
        Setari.CfgSet "SursaFisier", Fisier.SURSA_MANUAL
    End If
    Actualizeaza
End Sub

' Sursa Tichete: fisierul de intrare il descarca robotul din tichet; nu se alege de mana.
Private Function FisierDinTichet() As Boolean
    If Not EditorPasi.ModTichete() Then Exit Function
    FisierDinTichet = True
    MsgBox "Sursa e Tichete: fisierul de intrare il descarca robotul din primul tichet, la pornire, " & _
           "si Panoul il arata imediat dupa descarcare." & vbCrLf & vbCrLf & _
           "Ca sa alegi tu fisierul, alege intai Sursa: Fisiere.", vbInformation, "Robot SAP"
End Function

Public Sub Reimprospateaza()
    Setari.InvalideazaCache
    Actualizeaza
End Sub

Public Sub DeschideDownloads()
    On Error Resume Next
    Shell "explorer.exe """ & Fisier.DosarDownloads() & """", vbNormalFocus
End Sub

Public Sub ModTest()
    Setari.CfgSet "DryRun", "DA"
    Actualizeaza
End Sub


Public Sub ModReal()                              ' v3.46: fara intrebare; avertismentele raman in Panou
    Setari.CfgSet "DryRun", "NU"
    Actualizeaza
End Sub

' v3.81 (SENTRY MODE): robotul porneste pe un tichet din liste, ca pe o lista de un tichet (Flux.RuleazaDinSentry: problemele
' se sar, fara ferestre de raport). Selectia Tichet din Panou (TichetAles) revine la ce era. -> rezultatul pentru Sentry.
Public Function PornesteDinSentry(ByVal numar As String, ByVal acceptaNou As Boolean) As String
    Dim ales As String

    If Flux.InRulare Then Exit Function
    ales = Setari.CfgOptional("TichetAles", "")
    Setari.CfgSet "TichetAles", numar
    CurataOprirePentruTichetNou
    PregatesteRulare
    PornesteDinSentry = Flux.RuleazaDinSentry(numar, acceptaNou)
    On Error Resume Next
    Setari.CfgSet "TichetAles", ales
    Actualizeaza
End Function

' v3.81: robotul asteapta ceva de la tine dupa o oprire (Continua de la pasul / Continua lista)? Atunci Sentry nu porneste
' alt tichet peste el.
Public Function OprireNeterminata() As Boolean
    On Error Resume Next
    OprireNeterminata = (LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))) = "oprit") Or _
                        (CLng(Val(CStr(Pupitru.Valoare(Pupitru.PD_PAS_OPRIT)))) > 0) Or _
                        (Len(BrowserLogica.ListaTicheteCurata(CStr(Pupitru.Valoare(Pupitru.PD_LISTA_RAMASA)))) > 0)
End Function

Public Sub PornesteRobot()
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza deja.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    PregatesteRulare
    Flux.RuleazaFlux
End Sub

' "Continua de la pasul N" (v3.36, precompletat in v3.42): dupa o oprire, rularea continua de la pasul
' la care s-a oprit pana la sfarsit, cu inchiderea tichetului (Flux.RuleazaDeLaPas). Fara pas cunoscut
' (de ex. fisierul nu s-a salvat inainte de un crash): cere numarul, ca "alt pas...".
Public Sub ContinuaDeLaPas()
    Dim n As Long

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza deja.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    n = CLng(Val(CStr(Pupitru.Valoare(Pupitru.PD_PAS_OPRIT))))
    If LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))) = "oprit" And n > 0 Then
        PregatesteRulare
        Flux.RuleazaDeLaPas n
    Else
        ContinuaDeLaAltPas
    End If
End Sub

' v3.77: "Continua lista" (Panou): lista de tichete s-a oprit la un tichet. Sare peste el (sau, daca l-ai terminat cu
' Continua de la pasul, il numara rezolvat) si porneste lista cu tichetele ramase. Detaliile opririi sunt deja in Log
' (DIAGNOSTIC) si in Rezultate (OPRIT); raportul final cuprinde si tichetele de dinainte de oprire.
Public Sub ContinuaListaTichete()
    Dim rest As String, oprit As String
    Dim opritInca As Boolean

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza deja.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    On Error GoTo Eroare
    rest = BrowserLogica.ListaTicheteCurata(CStr(Pupitru.Valoare(Pupitru.PD_LISTA_RAMASA)))
    oprit = Trim$(CStr(Pupitru.Valoare(Pupitru.PD_TICHET_OPRIT)))
    If Len(rest) = 0 Then
        MsgBox "Nu e nicio lista de tichete oprita de continuat.", vbInformation, "Robot SAP"
        Actualizeaza
        Exit Sub
    End If
    opritInca = (LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE))) = "oprit")
    If MsgBox(BrowserLogica.IntrebareContinuaLista(oprit, rest, opritInca), vbYesNo + vbQuestion, _
              "Robot SAP - Continua lista") <> vbYes Then Exit Sub
    Flux.PregatesteContinuareLista oprit, opritInca
    If Not EditorPasi.ModTichete() Then Setari.CfgSet "ModProcesare", "TICHETE"
    Setari.CfgSet "TichetAles", rest
    CurataOprirePentruTichetNou True             ' cererea Continua lista ramane; RuleazaFlux o preia
    PregatesteRulare
    Flux.RuleazaFlux
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' "alt pas..." / "Continua de la un pas...": numarul pasului intr-o caseta (Cancel = nimic).
Public Sub ContinuaDeLaAltPas()
    Dim v As Variant
    Dim n As Long

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza deja.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    n = CLng(Val(CStr(Pupitru.Valoare(Pupitru.PD_PAS_OPRIT))))
    v = Application.InputBox("Continua de la pasul:", "Robot SAP", IIf(n > 0, n, ""), Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    If v < 1 Or v > 100000 Or v <> Int(v) Then
        MsgBox "Numarul pasului trebuie sa fie un numar intreg, de la 1 in sus.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    PregatesteRulare
    Flux.RuleazaDeLaPas CLng(v)
End Sub

' "Opreste dupa pasul N": caseta cu valoarea din Config (0 = toti pasii).
Public Sub CereOprireDupaPas()
    Dim v As Variant

    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    v = Application.InputBox("Opreste dupa pasul (0 = toti pasii):", "Robot SAP", _
                             CLng(Val(Setari.CfgOptional("RuleazaPanaLaPasul", "0"))), Type:=1)
    If VarType(v) = vbBoolean Then Exit Sub
    If v < 0 Or v > 100000 Or v <> Int(v) Then
        MsgBox """Opreste dupa pasul"" trebuie sa fie un numar intreg (0 = toti pasii).", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    Setari.CfgSet "RuleazaPanaLaPasul", CStr(CLng(v))
    Pupitru.Reda
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Randul Tichet (v3.46): "Primul Open" = robotul ia primul tichet Open al tau, cel mai vechi.
Public Sub TichetPrimul()
    If Flux.InRulare Then Exit Sub
    Setari.CfgSet "TichetAles", ""
    CurataOprirePentruTichetNou
    Actualizeaza
End Sub

Public Sub ComutaToateTicheteleOpen()
    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    If Not EditorPasi.ModTichete() Then Exit Sub
    If Len(BrowserLogica.ListaTicheteCurata(Setari.CfgOptional("TichetAles", ""))) > 0 Then Exit Sub

    Setari.CfgSet "TicheteToateOpen", IIf(Setari.CfgBoolOptional("TicheteToateOpen", False), "NU", "DA")
    CurataOprirePentruTichetNou
    Actualizeaza
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Randul Tichet: "Ales" = caseta cu numarul tichetului sau o lista de tichete de procesat automat.
Public Sub CereTichetAles()
    Dim v As String, lista As String, implicit As String, clip As String

    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    implicit = BrowserLogica.ListaTicheteCurata(Setari.CfgOptional("TichetAles", ""))
    clip = ListaTicheteDinClipboard()
    If Len(clip) > 0 And Len(implicit) = 0 Then implicit = clip
    v = InputBox("Numarul tichetului sau o lista de tichete (de ex. AFC0123456, AFC0123457):" & vbCrLf & vbCrLf & _
                 "Poti lipi mai multe numere separate prin spatiu, virgula, ; sau coloana din Excel." & vbCrLf & _
                 "Dupa fiecare tichet robotul asteapta 5 s si trece la urmatorul. Gol = revii la Primul Open.", _
                 "Robot SAP - Tichet / Lista tichete", implicit)
    If StrPtr(v) = 0 Then Exit Sub                ' Cancel: nu schimb nimic
    If Len(Trim$(v)) = 0 Or Trim$(v) = "0" Then
        Setari.CfgSet "TichetAles", ""
    Else
        lista = BrowserLogica.ListaTicheteCurata(v)
        If Len(lista) = 0 Then
            MsgBox "Numar de tichet nevalid (de ex. AFC0123456). Intr-o lista, toate numerele trebuie sa fie valide.", vbExclamation, "Robot SAP"
            Exit Sub
        End If
        Setari.CfgSet "TichetAles", lista
    End If
    CurataOprirePentruTichetNou
    Actualizeaza                                  ' rearanjeaza: butonul Ales isi schimba latimea dupa numar
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Daca in clipboard e o lista de mai multe tichete (de ex. o coloana din Excel), o pune pe un singur rand ca Ctrl+V in InputBox
' sa o lipeasca intreaga; un clipboard ocupat de alt program nu opreste deschiderea casetei.
Private Function ListaTicheteDinClipboard() As String
    Dim clip As String

    On Error Resume Next
    clip = BrowserLogica.ListaTicheteCurata(Clipboard.Citeste())
    If Err.Number = 0 And Len(clip) > 0 And BrowserLogica.NumarTicheteInLista(clip) > 1 Then
        Clipboard.Pune clip
        ListaTicheteDinClipboard = clip
    End If
    Err.Clear
End Function

' "Modifica" / "Restrange" / "Inapoi": configurarea intreaga sau rezumatul ei.
Public Sub ComutaConfigurare()
    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    Pupitru.Seteaza Pupitru.PD_CFG, IIf(CStr(Pupitru.Valoare(Pupitru.PD_CFG)) = "deschis", "strans", "deschis")
    Pupitru.Aranjeaza True
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Mesajul pentru o eroare a Panoului la un buton (in loc de dialogul VBA, al carui End reseteaza proiectul).
Private Sub EroarePanou(ByVal descr As String)
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "Nu am putut actualiza panoul:" & vbCrLf & descr & vbCrLf & vbCrLf & _
           "Daca se repeta: meniul " & ChrW(8943) & " > Refa panoul.", vbExclamation, "Robot SAP"
End Sub

' "Rulare cu poze": ca PORNESTE (in modul ales: Test sau Real), cu o poza a ecranului SAP
' dupa fiecare pas si o arhiva .zip, ca sa se vada unde a ajuns fiecare pas.
Public Sub PornesteRobotCuPoze()
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza deja.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    PregatesteRulare
    Flux.RuleazaCuPoze
End Sub

' "Pasi la 5 s" (debugging): ca PORNESTE, dar robotul asteapta DebugPauzaSec (5 s) inainte de
' fiecare pas, cu numaratoarea inversa scrisa pe buton. Cat ruleaza, un click pe buton = pauza /
' continua. Inainte de pas robotul aduce inapoi in fata fereastra pasului (SAP, popup sau browser).
Public Sub PornestePasCuPas()
    If Flux.InRulare Then
        If Flux.InPasCuPas Then
            Flux.RuleazaPasCuPas                  ' = pauza / continua
        Else
            MsgBox "Robotul ruleaza deja (nu cu pasi la 5 s).", vbInformation, "Robot SAP"
        End If
        Exit Sub
    End If
    PregatesteRulare
    Flux.RuleazaPasCuPas
End Sub

' Rularea "Pasi la 5 s": in locul lui PORNESTE apare Pauza / Reia (Pupitru); la sfarsit PORNESTE revine.
Public Sub EtichetaPasCuPas(ByVal activ As Boolean)
    On Error Resume Next
    Pupitru.Seteaza Pupitru.PD_PAS5, IIf(activ, "1", "0")
    Pupitru.Seteaza Pupitru.PD_PAUZA, "0"
    If activ Then Pupitru.RedaStare
End Sub

' In detaliul starii: "Pasul 23 in 5 s" ... "in 1 s"; in pauza "PAUZA - pasul 23" (si Reia in locul lui Pauza).
Public Sub NumaratoarePasCuPas(ByVal nrPas As Long, ByVal secunde As Long, ByVal pauza As Boolean)
    On Error Resume Next
    Pupitru.Seteaza Pupitru.PD_PAUZA, IIf(pauza, "1", "0")
    If pauza Then
        Pupitru.Seteaza Pupitru.PD_DETALIU, "PAUZA - pasul " & nrPas
    ElseIf secunde > 0 Then
        Pupitru.Seteaza Pupitru.PD_DETALIU, "Pasul " & nrPas & " in " & secunde & " s"
    Else
        Pupitru.Seteaza Pupitru.PD_DETALIU, "Pasul " & nrPas & " acum"
    End If
    Pupitru.RedaStare
End Sub

Private Function SecundeDebug() As String
    Dim x As Double

    On Error Resume Next
    x = Val(Setari.CfgOptional("DebugPauzaSec", "5"))
    If x < 0 Then x = 0
    SecundeDebug = CStr(x)
End Function

Public Sub OpresteRobot()
    Dim st As String

    If Flux.InRulare Then
        Tastatura.CereOprire
        Stare "Oprire ceruta... robotul se opreste la urmatorul pas."
        Exit Sub
    End If
    If Sentry.Activ() Then Sentry.Opreste "butonul OPRESTE"       ' v3.80
    st = LCase$(CStr(Pupitru.Valoare(Pupitru.PD_STARE)))
    If st = "oprit" Or st = "stoptest" Or CLng(Val(CStr(Pupitru.Valoare(Pupitru.PD_PAS_OPRIT)))) > 0 Then
        ReseteazaStareOprita
    End If
End Sub

' Dupa o oprire (de ex. la pasul 2): butonul OPRESTE reseteaza starea oprita la Pregatit ca sa poti incepe cu alt tichet.
Private Sub ReseteazaStareOprita()
    On Error GoTo Eroare
    CurataOprirePentruTichetNou
    If EditorPasi.ModTichete() Then Setari.CfgSet "TichetAles", ""
    Actualizeaza
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

Private Sub CurataOprirePentruTichetNou(Optional ByVal pastreazaLista As Boolean = False)
    On Error Resume Next
    Flux.ReseteazaRulareOprita
    EditorPasi.StareRulareInceput Setari.FoaiePasiActiva()
    If EditorPasi.ModTichete() Then
        Setari.CfgSet "SistemActiv", ""
        Setari.InvalideazaCache
        EditorPasi.StareRulareInceput Setari.FoaiePasiActiva()
    End If
    Pupitru.Seteaza Pupitru.PD_STARE, "pregatit"
    Pupitru.Seteaza Pupitru.PD_PAS_OPRIT, 0
    Pupitru.Seteaza Pupitru.PD_PAS, 0
    Pupitru.Seteaza Pupitru.PD_TOTAL, 0
    Pupitru.Seteaza Pupitru.PD_BLOCURI_PASI, ""
    Pupitru.Seteaza Pupitru.PD_DURATA, ""
    Pupitru.Seteaza Pupitru.PD_DETALIU, ""
    If Not pastreazaLista Then Flux.UitaListaOprita     ' v3.77: si butonul Continua lista
    On Error GoTo 0
End Sub

' Butonul din bara Panoului: modul concentrare pornit / oprit (Config: ModConcentrare).
Public Sub ComutaConcentrare()
    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    If Setari.CfgBoolOptional("ModConcentrare", False) Then
        Setari.CfgSet "ModConcentrare", "NU"
        Fereastra.ConcentrareRestaureaza
    Else
        Setari.CfgSet "ModConcentrare", "DA"
        Fereastra.ConcentrareAplica
    End If
    Setari.InvalideazaCache
    Pupitru.Aranjeaza True
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Meniurile Panoului (pop-up, Pupitru.ArataMeniu): randuri "Text|Modul.Macro".
Public Sub MeniuFoi()
    Pupitru.ArataMeniu "Config|Interfata.ArataConfig" & vbLf & "Pasi (sistem activ)|Interfata.ArataPasi" & vbLf & _
                       "Log|Interfata.ArataLog" & vbLf & "Rezultate|Interfata.ArataRezultate"
End Sub

Public Sub MeniuModuri()
    Pupitru.ArataMeniu ListaModuri()
End Sub

Private Function ListaModuri() As String
    ListaModuri = "Pasi la " & SecundeDebug() & " s|Interfata.PornestePasCuPas" & vbLf & _
                  "Rulare cu poze|Interfata.PornesteRobotCuPoze" & vbLf & _
                  "Continua de la un pas...|Interfata.ContinuaDeLaAltPas"
    ' v3.77: dupa oprirea unei liste de tichete (si pe ferestrele mici, unde butonul nu incape)
    If BrowserLogica.NumarTicheteInLista(CStr(Pupitru.Valoare(Pupitru.PD_LISTA_RAMASA))) > 0 Then
        ListaModuri = ListaModuri & vbLf & "Continua lista de tichete|Interfata.ContinuaListaTichete"
    End If
End Function

' Unelte (folosite rar); cand "Alte moduri" nu incape pe Panou (ferestre mici), si modurile.
Public Sub MeniuUnelte()
    Dim lista As String

    lista = "Invata sistem nou|Interfata.PornesteInvatare" & vbLf & _
            "Invata SAP UI nou|Interfata.PornesteInvatareUI" & vbLf & _
            "Stop inregistrare|Interfata.OpresteInregistrari" & vbLf & _
            "Teste|Interfata.RuleazaTeste" & vbLf & _
            "Goleste Log|Interfata.GolesteLog" & vbLf & _
            "Pregateste foile|Foi.PregatesteToate" & vbLf & _
            "Refa panoul|Interfata.RefaPanou" & vbLf & _
            "Test ServiceNow|Tichete.TestServiceNow" & vbLf & _
            "Opreste msedgedriver|Browser.OpresteDriverDinMeniu" & vbLf & _
            "Proba tichet ales|Tichete.ProbaTichetAles" & vbLf & _
            "Diagnostic aprobare|Tichete.DiagnosticAprobare" & vbLf & _
            IIf(Sentry.Activ(), "Opreste SENTRY MODE", "Porneste SENTRY MODE") & "|Sentry.Comuta" & vbLf & _
            "Diagnostic Sentry (doar citire)|Sentry.Diagnostic" & vbLf & _
            "Listele SENTRY (pornesti / opresti)...|Sentry.Meniu" & vbLf & _
            "Raportul ultimei liste|Interfata.ArataRaportLista" & vbLf & _
            "Mail de proba (notificari)|Notificari.Proba" & vbLf & _
            "Cutia neagra (ultima)|CutieNeagra.ArataUltima" & vbLf & _
            "Dosar 3rdPartyHCGB...|Binder.AlegeDosarSpares" & vbLf & _
            "Dosar share 3rdPartyHCGB...|Ep1.AlegeDosarShare" & vbLf & _
            "Masoara fereastra|Fereastra.MasoaraFereastra"
    lista = lista & vbLf & "Licenta|Licenta.Deschide"
    If Not Flux.InRulare And Not Pupitru.Vizibil("pp_moduri") Then lista = ListaModuri() & vbLf & lista
    Pupitru.ArataMeniu lista
End Sub

' v3.79 (N7): raportul ultimei liste de tichete (sau al aprobarii unui singur tichet), din fisierul pastrat in Downloads.
Public Sub ArataRaportLista()
    Dim cale As String

    On Error GoTo Eroare
    cale = Trim$(CStr(Pupitru.Valoare(Pupitru.PD_RAPORT_LISTA)))
    If Len(cale) = 0 Then
        MsgBox "Nu e inca niciun raport de lista salvat.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    If Len(Dir$(cale)) = 0 Then
        MsgBox "Raportul ultimei liste nu mai exista:" & vbCrLf & cale, vbExclamation, "Robot SAP"
        Exit Sub
    End If
    Shell "notepad.exe """ & cale & """", vbNormalFocus
    Exit Sub
Eroare:
    EroarePanou Err.Description
End Sub

' Navigare
Public Sub ArataPanou()
    ArataFoaia FOAIE_PANOU
End Sub

Public Sub ArataConfig()
    ArataFoaia Setari.FOAIE_CONFIG
End Sub

Public Sub ArataPasi()
    ArataFoaia Setari.NumeFoaiePasi(Setari.ProfilActiv())
End Sub

Public Sub ArataLog()
    Dim ws As Worksheet

    ArataFoaia Foi.FOAIE_LOG
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
    On Error Resume Next
    ws.Cells(ws.Cells(ws.Rows.Count, 1).End(xlUp).Row, 1).Select   ' cele mai noi randuri
End Sub

Public Sub ArataRezultate()
    ArataFoaia Foi.FOAIE_REZ
End Sub

' Unelte
Public Sub PornesteDiagnostic()
    Diagnostic.InregistreazaFerestre
End Sub

Public Sub OpresteDiagnostic()
    Diagnostic.OpresteInregistrarea
End Sub

' Invata sistem nou: inregistrarea fluxului facut de mana (vezi Inregistrare, Interpretor).
Public Sub PornesteInvatare()
    Inregistrare.Porneste
End Sub

' "Invata SAP UI nou": inregistrare cu poze a ecranelor SAP, pentru harta ecranelor.
Public Sub PornesteInvatareUI()
    Inregistrare.PornesteUI
End Sub

' Opreste inregistrarea pornita (cea noua sau diagnosticul din foaia Log).
Public Sub OpresteInregistrari()
    If Inregistrare.InRulare Then
        Inregistrare.Opreste
    Else
        Diagnostic.OpresteInregistrarea
    End If
End Sub

Public Sub GolesteLog()
    If MsgBox("Golesc foaia Log?", vbYesNo + vbQuestion, "Robot SAP") = vbYes Then Diagnostic.GolesteLog
End Sub

Public Sub RuleazaTeste()
    Dim r As String

    r = InputBox("Ce test rulez?" & vbCrLf & vbCrLf & _
                 "1 - Clipboard (scriere si citire)" & vbCrLf & _
                 "2 - Notepad (taste + lipire)" & vbCrLf & _
                 "3 - Oprire de urgenta" & vbCrLf & _
                 "4 - Gasire fereastra SAP (sistemul activ)" & vbCrLf & _
                 "5 - ASTEAPTA_SCHIMBARE (detectarea schimbarii ecranului, in Notepad)" & vbCrLf & _
                 "6 - Tastare directa a textului, fara clipboard (in Notepad)" & vbCrLf & _
                 "7 - Tichete: legatura cu Edge-ul robotului (nu schimba nimic in ServiceNow)" & vbCrLf & _
                 "8 - Tichete: primul tichet si formularul lui (doar citire)", "Robot SAP - teste", "1")
    Select Case Trim$(r)
        Case "1": Teste.Test1_Clipboard
        Case "2": Teste.Test2_Notepad
        Case "3": Teste.Test3_Oprire
        Case "4": Teste.Test4_SapCitire
        Case "5": Teste.Test5_AsteaptaSchimbare
        Case "6": Teste.Test6_TastareText
        Case "7": Browser.TestLegatura
        Case "8": Tichete.TestCitire
    End Select
End Sub

' Compatibilitate cu versiunea 2.
Public Sub ButoanePeFoaie(ByVal ws As Worksheet)
    Foi.ButoanePeFoaie ws
End Sub

' Ce sistem / bloc reprezinta forma apasata (AlternativeText).
Private Function ValoareButonApasat() As String
    Dim nume As String

    On Error Resume Next
    nume = CStr(Application.Caller)
    ValoareButonApasat = ThisWorkbook.Worksheets(FOAIE_PANOU).Shapes(nume).AlternativeText
End Function

' =====================================================================
'  Interne: afisare
' =====================================================================
Private Sub AfiseazaFisier(ByVal cale As String, ByVal motiv As String, ByVal auto As Boolean)
    Dim nume As String, dosar As String, modificat As String, marime As String, formular As String, st As String
    Dim nivel As Long

    If Len(cale) > 0 Then
        If Len(Dir(cale)) = 0 Then
            motiv = "Fisierul nu mai exista: " & cale
            cale = ""
        End If
    End If
    If Len(cale) = 0 Then
        ScrieFisier "-", IIf(auto, Fisier.DosarDownloads(), ""), "", "", Sym(10006) & motiv
        Pupitru.Seteaza Pupitru.PD_SABLON, "0"
        Exit Sub
    End If
    Fisier.Descrie cale, nume, dosar, modificat, marime
    st = Sym(10004) & IIf(auto, "Cel mai nou fisier din Downloads. Gata de rulare.", "Fisier ales manual. Gata de rulare.")
    ' formular invatat (foaia Sabloane)?
    formular = Sabloane.StarePentruPanou(cale, nivel)
    If nivel = 1 Then
        st = Sym(10004) & formular
    ElseIf nivel = 2 Then
        st = Sym(9888) & formular
    End If
    ScrieFisier nume, dosar, modificat, marime, st
    Pupitru.Seteaza Pupitru.PD_SABLON, "1"
End Sub

' Sursa Tichete: inainte de descarcare spune de unde vine fisierul; dupa descarcare arata formularul
' descarcat din tichet (si sistemul ales dupa el).
Private Sub AfiseazaFisierTichet(ByVal cale As String)
    Dim nume As String, dosar As String, modificat As String, marime As String, formular As String
    Dim tichet As String, st As String
    Dim nivel As Long

    Pupitru.Seteaza Pupitru.PD_SABLON, "0"
    If Len(cale) > 0 Then
        If Len(Dir(cale)) = 0 Then cale = ""
    End If
    If Len(cale) = 0 Then
        ScrieFisier "(il descarca robotul din tichet)", Fisier.DosarDownloads(), "", "", _
                    Sym(11015) & "Formularul vine din primul tichet, la pornire."
        Exit Sub
    End If
    Fisier.Descrie cale, nume, dosar, modificat, marime
    tichet = Flux.TichetCurent()
    st = Sym(10004) & "Descarcat din tichet" & IIf(Len(tichet) > 0, " " & tichet, "") & "."
    formular = Sabloane.StarePentruPanou(cale, nivel)
    If nivel = 1 Then
        st = Sym(10004) & IIf(Len(tichet) > 0, tichet & ":  ", "") & formular
    ElseIf nivel = 2 Then
        st = Sym(9888) & formular
    End If
    ScrieFisier nume, dosar, modificat, marime, st
End Sub

Private Sub ScrieFisier(ByVal nume As String, ByVal dosar As String, ByVal modificat As String, ByVal marime As String, _
                        ByVal st As String)
    Pupitru.Seteaza Pupitru.PD_FISIER, nume
    Pupitru.Seteaza Pupitru.PD_DOSAR, dosar
    Pupitru.Seteaza Pupitru.PD_MODIFICAT, modificat
    Pupitru.Seteaza Pupitru.PD_MARIME, marime
    Pupitru.Seteaza Pupitru.PD_STARE_FISIER, st
End Sub

' Comenzi / facturi / tichet din Rezultate pentru fisierul curent, Atentie, ultima rulare din Log.
Private Sub Statistici(ByVal cale As String, ByVal modTichete As Boolean)
    Dim wsR As Worksheet, wsL As Worksheet
    Dim v As Variant, ultima As Variant
    Dim r As Long, ultim As Long
    Dim comenzi As Long, facturi As Long
    Dim mesaj As String, avertizare As String, sarite As String, tichet As String
    Dim inchis As Boolean, rez As Variant

    Set wsR = Foi.FoaieDupaNume(Foi.FOAIE_REZ)
    Set wsL = Foi.FoaieDupaNume(Foi.FOAIE_LOG)
    If modTichete Then tichet = Flux.TichetCurent()
    If Not wsR Is Nothing And (Len(cale) > 0 Or Len(tichet) > 0) Then
        ultim = wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row
        If ultim > Foi.RAND_CAP_REZ Then
            v = wsR.Range(wsR.Cells(Foi.RAND_CAP_REZ + 1, 1), wsR.Cells(ultim, Foi.R_NR_COL)).Value
            rez = RezultateLogica.RezumatPeFisier(v, 1, cale, tichet)
            If IsArray(rez) Then
                tichet = rez(1, 2)
                comenzi = rez(1, 5)
                facturi = rez(1, 6)
                inchis = rez(1, 9)
            End If
        End If
    End If
    ' contorul apare doar daca pasii sistemului activ citesc numerele (CITESTE sau EXPORT);
    ' de ex. PT nu citeste numarul comenzii (pasii VA03 sunt opriti): fara contor de comenzi
    Pupitru.Seteaza Pupitru.PD_COMENZI, IIf(SistemulCitesteNumere("COMANDA"), CStr(comenzi), "")
    Pupitru.Seteaza Pupitru.PD_FACTURI, IIf(SistemulCitesteNumere("FACTURA"), CStr(facturi), "")
    Pupitru.Seteaza Pupitru.PD_TICHET, tichet & IIf(inchis And Len(tichet) > 0, " " & ChrW(10004), "")

    If comenzi + facturi > 0 Then
        avertizare = "Fisierul acesta a fost deja procesat. O noua rulare REALA poate crea comenzi duble."
    End If
    sarite = Setari.CfgOptional("BlocuriSarite", "")
    If Len(sarite) > 0 Then
        If Len(avertizare) > 0 Then avertizare = avertizare & "   " & Sym(9888)
        avertizare = avertizare & "Blocuri sarite: " & Replace(sarite, ";", ", ")
    End If
    Pupitru.Seteaza Pupitru.PD_ATENTIE, avertizare

    ' Ultima rulare: ora ultimului rand din Log cu SFARSIT sau OPRIT
    If Not Flux.InRulare And Not wsL Is Nothing Then
        ultima = ""
        ultim = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
        If ultim > Foi.RAND_CAP_LOG Then
            v = wsL.Range(wsL.Cells(Foi.RAND_CAP_LOG + 1, 1), wsL.Cells(ultim, Foi.L_NR_COL)).Value
            For r = UBound(v, 1) To 1 Step -1
                mesaj = CStr(v(r, Foi.L_MESAJ))
                If Left$(mesaj, 8) = "SFARSIT." Or Left$(mesaj, 6) = "OPRIT:" Then
                    If IsDate(v(r, Foi.L_ORA)) Then ultima = CDate(v(r, Foi.L_ORA))
                    Exit For
                End If
            Next r
        End If
        Pupitru.Seteaza Pupitru.PD_ULTIMA, ultima
    End If
End Sub

' Pasii activi ai sistemului activ citesc numerele de acest tip (COMANDA / FACTURA)?
' CITESTE COMANDA|FACTURA sau EXPORT ...;COMENZI|FACTURI. Daca nu stiu: da (contorul ramane).
Private Function SistemulCitesteNumere(ByVal tip As String) As Boolean
    Dim wsP As Worksheet
    Dim v As Variant
    Dim r As Long
    Dim act As String, valoare As String, export As String

    On Error GoTo NuStiu
    export = ";" & IIf(tip = "COMANDA", "COMENZI", "FACTURI")
    Set wsP = Setari.FoaiePasiActiva()
    v = EditorPasi.CitestePasi(wsP)
    For r = 1 To UBound(v, 1)
        If EditorPasi.EsteActiv(v, r) Then
            act = UCase$(Trim$(CStr(v(r, EditorPasi.P_ACT))))
            valoare = UCase$(Trim$(CStr(v(r, EditorPasi.P_VAL))))
            If act = "CITESTE" And valoare = tip Then
                SistemulCitesteNumere = True
                Exit Function
            End If
            If act = "EXPORT" And Right$(valoare, Len(export)) = export Then
                SistemulCitesteNumere = True
                Exit Function
            End If
        End If
    Next r
    Exit Function
NuStiu:
    SistemulCitesteNumere = True
End Function

Private Sub ArataFoaia(ByVal nume As String)
    Dim ws As Worksheet

    Set ws = Foi.FoaieDupaNume(nume)
    If ws Is Nothing Then
        MsgBox "Foaia """ & nume & """ nu exista inca. Apasa ""Pregateste foile"".", vbInformation, "Robot SAP"
        Exit Sub
    End If
    ws.Activate
    ws.Range("A1").Select
End Sub

Private Function FoaiePanou() As Worksheet
    Set FoaiePanou = Foi.FoaieSauNoua(FOAIE_PANOU, 1)
End Function
