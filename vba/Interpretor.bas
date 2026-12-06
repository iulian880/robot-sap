Attribute VB_Name = "Interpretor"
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
'  Interpretor - din inregistrare (foaia Inregistrare) propune pasii si
'  setarile unui sistem, in foaia Propunere. Poti corecta propunerea;
'  "Aplica" o scrie in Pasi_<sistem> si in coloana sistemului din Config.
'  "Invata diferenta": propune doar pasii de adaugat inainte de pasul la
'  care s-a oprit robotul; "Aplica" ii adauga acolo (pasii de acum raman).
'  Deducerile sunt in InterpretorLogica.
' =====================================================================

Public Const FOAIE_PROPUNERE As String = "Propunere"
Private Const CEL_SISTEM As String = "B6"
Private Const CEL_MODEL As String = "D6"
Private Const CEL_DATA As String = "F6"
Private Const CEL_REZUMAT As String = "G6"
Private Const CEL_FORMULAR As String = "L6"   ' formularul din care vin valorile ({F:...})
Private Const CEL_INSERARE As String = "O6"   ' diferenta: pasii se adauga inainte de acest pas
Private Const FARA_MODEL As String = "-"
Private Const RAND_CFG_CAP As Long = 8
Private Const MAX_CFG As Long = 8
Private Const RAND_PASI_CAP As Long = 19
Private Const NR_COL_PROP As Long = 16
' setarile propuse
Private Const C_CHEIE As Long = 3
Private Const C_APLIC As Long = 4
Private Const C_VALOARE As Long = 5
Private Const C_ACUM As Long = 6
Private Const C_DECE As Long = 7
' coloanele in plus fata de foaia de pasi
Private Const C_SURSA As Long = 11
Private Const C_VERIF As Long = 12
Private Const C_DURATA As Long = 13
Private Const C_INTARZIERE As Long = 14
Private Const C_VAZUT As Long = 15
Private Const C_CAPTURA As Long = 16

' ---------------------------------------------------------------------
'  Butonul "Interpreteaza" (si intrebarea de la sfarsitul inregistrarii).
' ---------------------------------------------------------------------
Public Sub InterpreteazaInregistrarea()
    Dim wsI As Worksheet, wsM As Worksheet
    Dim E() As Variant, nE As Long
    Dim dataInreg As Date
    Dim sistem As String, model As String, implicit As String, motiv As String, lista As String, baza As String
    Dim Mo As Variant, nMo As Long
    Dim acum(1 To 4) As Variant
    Dim P As Variant, cfg As Variant
    Dim nP As Long, nCfg As Long, nVerif As Long, i As Long
    Dim rezumat As String, zip As String
    Dim nrErr As Long, descr As String
    Dim cale As String, sablon As String, sistemSablon As String, numeFisier As String
    Dim C As Variant, nC As Long

    If Inregistrare.InRulare Then
        MsgBox "Opreste intai inregistrarea (Stop inregistrare sau tasta Pause).", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza. Opreste-l intai.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    ' ultima inregistrare e o diferenta (Invata diferenta): doar pasii de adaugat
    Dim difPas As Long, difSistem As String, difBloc As String, difFer As String, difTitlu As String, difEroare As String
    If Inregistrare.ContextDiferenta(difPas, difSistem, difBloc, difFer, difTitlu, difEroare) Then
        InterpreteazaDiferenta
        Exit Sub
    End If
    Set wsI = Foi.FoaieDupaNume(Inregistrare.FOAIE_INREG)
    If wsI Is Nothing Then
        MsgBox "Nu exista inca nicio inregistrare. Apasa intai ""Invata sistem nou"" in Panou.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    CitesteEvenimente wsI, E, nE, dataInreg
    If nE < 3 Then
        MsgBox "Inregistrarea e goala. Apasa ""Invata sistem nou"" si parcurge fluxul in SAP.", vbInformation, "Robot SAP"
        Exit Sub
    End If

    ' formularul de intrare folosit la inregistrare: textele tastate din el devin {F:camp}
    cale = Inregistrare.FisierInregistrare()
    If Len(cale) = 0 Then cale = FisierIntrareAcum()
    If Len(cale) > 0 Then
        numeFisier = Mid$(cale, InStrRev(cale, "\") + 1)
        If InStrRev(numeFisier, ".") > 1 Then numeFisier = Left$(numeFisier, InStrRev(numeFisier, ".") - 1)
        Application.StatusBar = "Robot SAP: citesc formularul de intrare..."
        If Not Sabloane.CampuriPentruInterpretare(cale, C, nC, sablon, sistemSablon) Then nC = 0
        Application.StatusBar = False
    End If

    ' sistemul si modelul (implicit: cele din propunerea de dinainte)
    lista = ListaProfile()
    implicit = ValoareDinPropunere(CEL_SISTEM, "SISTEM_NOU")
    If Len(sistemSablon) > 0 Then
        implicit = sistemSablon
    ElseIf Len(sablon) > 0 Then
        implicit = sablon
    End If
    sistem = Trim$(InputBox("Pentru ce sistem propun pasii?" & vbCrLf & vbCrLf & _
                            "Sisteme existente: " & lista & vbCrLf & _
                            "Poti scrie si un nume nou (litere, cifre, _).", "Robot SAP - invata sistem nou", implicit))
    If Len(sistem) = 0 Then Exit Sub
    If Not ProfilExista(sistem) Then
        motiv = Setari.NumeProfilInvalid(sistem)
        If Len(motiv) > 0 Then
            MsgBox motiv, vbExclamation, "Robot SAP"
            Exit Sub
        End If
    End If
    ' un formular (VA01, VF01 facute de mana) nu seamana cu fluxul de incarcare: implicit fara model
    implicit = ValoareDinPropunere(CEL_MODEL, PrimulAltProfil(sistem))
    If nC > 0 Then implicit = FARA_MODEL
    model = Trim$(InputBox("Cu pasii carui sistem compar inregistrarea?" & vbCrLf & _
                           "(modelul: un sistem care merge deja, cu aceleasi tranzactii)" & vbCrLf & vbCrLf & _
                           "Sisteme: " & lista & vbCrLf & _
                           FARA_MODEL & " = fara model: pasii vin doar din inregistrare (de ex. VA01 + VF01)." & _
                           IIf(nC > 0, vbCrLf & vbCrLf & "Fisierul de intrare este formularul " & sablon & ": leg valorile tastate de cele " & nC & " campuri completate.", ""), _
                           "Robot SAP - invata sistem nou", implicit))
    If Len(model) = 0 Then Exit Sub
    If model <> FARA_MODEL Then
        If Not ProfilExista(model) Then
            MsgBox "Nu exista sistemul '" & model & "'. Sisteme: " & lista & " (sau " & FARA_MODEL & " = fara model)", vbExclamation, "Robot SAP"
            Exit Sub
        End If
        Set wsM = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(model))
        If wsM Is Nothing Then
            MsgBox "Sistemul " & model & " nu are foaie de pasi (" & Setari.NumeFoaiePasi(model) & ").", vbExclamation, "Robot SAP"
            Exit Sub
        End If
    End If

    On Error GoTo Eroare
    If model = FARA_MODEL Then
        ReDim Mo(1 To 1, 1 To EditorPasi.NR_COL_PASI)
        nMo = 0
    Else
        Mo = EditorPasi.CitestePasi(wsM)
        nMo = UBound(Mo, 1)
    End If
    ' valorile de acum: ale sistemului, daca exista; altfel ale modelului (de la el le-ar mosteni)
    baza = IIf(ProfilExista(sistem), sistem, IIf(model = FARA_MODEL, Setari.ProfilActiv(), model))
    acum(1) = Setari.ValoarePentruProfil("SapClase", baza)
    acum(2) = Setari.ValoarePentruProfil("PopupClase", baza)
    acum(3) = Val(Setari.ValoarePentruProfil("TimeoutSec", baza))
    acum(4) = Val(Setari.ValoarePentruProfil("TimeoutExportSec", baza))

    Application.StatusBar = "Robot SAP: interpretez inregistrarea..."
    InterpretorLogica.SeteazaCampuri C, nC, numeFisier
    InterpretorLogica.Interpreteaza E, nE, Mo, nMo, dataInreg, acum, P, nP, cfg, nCfg, rezumat
    Application.StatusBar = False
    ' modelul ales era alt flux (alte tranzactii): propunerea e fara model
    motiv = InterpretorLogica.ModelIgnorat()
    If Len(motiv) > 0 Then
        motiv = "Am lasat deoparte modelul " & model & ": " & motiv & ". Propunerea e fara model (pasii vin doar din inregistrare)."
        model = FARA_MODEL
        If Not ProfilExista(sistem) Then baza = Setari.ProfilActiv()
    End If
    ScriePropunerea sistem, model, dataInreg, rezumat, P, nP, cfg, nCfg, baza, IIf(nC > 0, sablon, "")

    For i = 1 To nP
        If CStr(P(i, InterpretorLogica.ST_VERIF)) = InterpretorLogica.VERIFICA Then nVerif = nVerif + 1
    Next i
    ' arhiva cu capturile si cu propunerea, daca inregistrarea are capturi
    zip = Inregistrare.FaArhiva()
    MsgBox "Propunerea pentru " & sistem & " e in foaia " & FOAIE_PROPUNERE & "." & vbCrLf & vbCrLf & _
           IIf(Len(motiv) > 0, motiv & vbCrLf & vbCrLf, "") & _
           rezumat & vbCrLf & nCfg & " setari propuse pentru Config." & vbCrLf & _
           IIf(nC > 0, "Valorile din formularul " & sablon & " apar ca {F:camp} (Observatii spune din ce celula)." & vbCrLf, "") & vbCrLf & _
           IIf(nVerif > 0, "Uita-te intai la randurile galbene (VERIFICA): Observatii spune de ce. " & _
                           "Poti corecta direct in foaie." & vbCrLf, "") & _
           "Apoi apasa ""Aplica""." & _
           IIf(Len(zip) > 0, vbCrLf & vbCrLf & "Arhiva cu capturile de ecran (pentru interpretare in conversatie):" & vbCrLf & zip, ""), _
           vbInformation, "Robot SAP"
    If Len(zip) > 0 Then Capturi.ArataInExplorer zip
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.StatusBar = False
    MsgBox "Nu am putut interpreta inregistrarea:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

Public Sub Reinterpreteaza()
    InterpreteazaInregistrarea
End Sub

' ---------------------------------------------------------------------
'  "Invata diferenta": bucata facuta de mana dupa oprirea robotului la
'  pasul N devine pasi de adaugat inainte de pasul N (fara model). O
'  fereastra noua (popup) devine optionala: pasii de pe ea ruleaza doar
'  daca apare. Restul raman de verificat.
' ---------------------------------------------------------------------
Public Sub InterpreteazaDiferenta()
    Dim wsI As Worksheet, wsP As Worksheet
    Dim E() As Variant, nE As Long
    Dim dataInreg As Date
    Dim nrPas As Long, sistem As String, bloc As String, fer As String, titlu As String, eroare As String
    Dim Mo As Variant
    Dim acum(1 To 4) As Variant
    Dim P As Variant, cfg As Variant
    Dim nP As Long, nCfg As Long
    Dim rezumat As String, rezDif As String, zip As String
    Dim cale As String, sablon As String, sistemSablon As String, numeFisier As String
    Dim C As Variant, nC As Long
    Dim nrErr As Long, descr As String

    If Inregistrare.InRulare Or Flux.InRulare Then
        MsgBox "Opreste intai robotul sau inregistrarea.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    If Not Inregistrare.ContextDiferenta(nrPas, sistem, bloc, fer, titlu, eroare) Then
        MsgBox "Ultima inregistrare nu e o diferenta (Invata diferenta porneste dupa o oprire a robotului).", vbInformation, "Robot SAP"
        Exit Sub
    End If
    If Not ProfilExista(sistem) Then
        MsgBox "Sistemul " & sistem & " nu mai exista.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    Set wsI = Foi.FoaieDupaNume(Inregistrare.FOAIE_INREG)
    CitesteEvenimente wsI, E, nE, dataInreg

    On Error GoTo Eroare
    cale = Inregistrare.FisierInregistrare()
    If Len(cale) > 0 Then
        numeFisier = Mid$(cale, InStrRev(cale, "\") + 1)
        If InStrRev(numeFisier, ".") > 1 Then numeFisier = Left$(numeFisier, InStrRev(numeFisier, ".") - 1)
        Application.StatusBar = "Robot SAP: citesc formularul de intrare..."
        If Not Sabloane.CampuriPentruInterpretare(cale, C, nC, sablon, sistemSablon) Then nC = 0
        Application.StatusBar = False
    End If
    ReDim Mo(1 To 1, 1 To EditorPasi.NR_COL_PASI)
    acum(1) = Setari.ValoarePentruProfil("SapClase", sistem)
    acum(2) = Setari.ValoarePentruProfil("PopupClase", sistem)
    acum(3) = Val(Setari.ValoarePentruProfil("TimeoutSec", sistem))
    acum(4) = Val(Setari.ValoarePentruProfil("TimeoutExportSec", sistem))

    Application.StatusBar = "Robot SAP: interpretez diferenta..."
    InterpretorLogica.SeteazaCampuri C, nC, numeFisier
    InterpretorLogica.Interpreteaza E, nE, Mo, 0, dataInreg, acum, P, nP, cfg, nCfg, rezumat
    rezDif = InterpretorLogica.PasiDiferenta(P, nP, fer, titlu, bloc)
    Application.StatusBar = False
    ScriePropunerea sistem, FARA_MODEL, dataInreg, rezDif & "  " & rezumat, P, nP, cfg, 0, sistem, IIf(nC > 0, sablon, "")
    Set wsP = Foi.FoaieDupaNume(FOAIE_PROPUNERE)
    wsP.Range("N6").Value = "Adaug inainte de pasul:"
    wsP.Range(CEL_INSERARE).Value = nrPas
    wsP.Range("N6:O6").Font.Bold = True
    Tema.Banner wsP, NR_COL_PROP, "DIFERENTA  -  pasi de adaugat inainte de pasul " & nrPas & " (" & sistem & ")", _
        "Din ce ai facut de mana dupa ce robotul s-a oprit. Aplica ii adauga in " & Setari.NumeFoaiePasi(sistem) & _
        " inainte de pasul " & nrPas & "; pasii de acum raman. Galben = de verificat (Observatii spune de ce)."

    zip = Inregistrare.FaArhiva()
    MsgBox "Propunerea e in foaia " & FOAIE_PROPUNERE & ": " & nP & " pasi de adaugat in " & Setari.NumeFoaiePasi(sistem) & _
           ", inainte de pasul " & nrPas & "." & vbCrLf & vbCrLf & rezDif & vbCrLf & rezumat & vbCrLf & vbCrLf & _
           "Verifica-i, apoi apasa ""Aplica"" (pasii de acum raman)." & vbCrLf & _
           "Click-urile nu le poate repeta robotul: pentru ele trimite arhiva si primesti pasii cu taste." & _
           IIf(Len(zip) > 0, vbCrLf & vbCrLf & "Arhiva (rularea + ce ai facut de mana, cu poze):" & vbCrLf & zip, ""), _
           vbInformation, "Robot SAP"
    If Len(zip) > 0 Then Capturi.ArataInExplorer zip
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.StatusBar = False
    MsgBox "Nu am putut interpreta diferenta:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

Public Sub ArataInregistrarea()
    Dim ws As Worksheet

    Set ws = Inregistrare.AsiguraFoaie()
    ws.Activate
End Sub

' ---------------------------------------------------------------------
'  Butonul "Aplica": pasii in Pasi_<sistem>, setarile in Config.
' ---------------------------------------------------------------------
Public Sub Aplica()
    Dim ws As Worksheet, wsP As Worksheet
    Dim sistem As String, model As String, motiv As String, formular As String
    Dim ultim As Long, n As Long, r As Long, c As Long, nCfg As Long, nVerif As Long
    Dim v As Variant
    Dim pasi() As Variant
    Dim exista As Boolean
    Dim nrErr As Long, descr As String
    Dim insereazaLa As Long

    If Flux.InRulare Or Inregistrare.InRulare Then
        MsgBox "Opreste intai robotul sau inregistrarea.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    Set ws = Foi.FoaieDupaNume(FOAIE_PROPUNERE)
    If ws Is Nothing Then
        MsgBox "Nu exista nicio propunere. Inregistreaza intai fluxul (""Invata sistem nou"").", vbInformation, "Robot SAP"
        Exit Sub
    End If
    sistem = Trim$(CStr(ws.Range(CEL_SISTEM).Value))
    model = Trim$(CStr(ws.Range(CEL_MODEL).Value))
    formular = Trim$(CStr(ws.Range(CEL_FORMULAR).Value))
    If IsNumeric(ws.Range(CEL_INSERARE).Value) And Len(Trim$(CStr(ws.Range(CEL_INSERARE).Value))) > 0 Then
        insereazaLa = CLng(ws.Range(CEL_INSERARE).Value)
    End If
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If Len(sistem) = 0 Or ultim <= RAND_PASI_CAP Then
        MsgBox "Propunerea e goala.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    exista = ProfilExista(sistem)
    If Not exista Then
        motiv = Setari.NumeProfilInvalid(sistem)
        If Len(motiv) > 0 Then
            MsgBox motiv, vbExclamation, "Robot SAP"
            Exit Sub
        End If
    End If

    v = ws.Range(ws.Cells(RAND_PASI_CAP + 1, 1), ws.Cells(ultim, NR_COL_PROP)).Value
    n = UBound(v, 1)
    ReDim pasi(1 To n, 1 To EditorPasi.NR_COL_PASI)
    For r = 1 To n
        For c = 1 To EditorPasi.NR_COL_PASI
            pasi(r, c) = v(r, c)
        Next c
        If UCase$(Trim$(CStr(v(r, C_VERIF)))) = InterpretorLogica.VERIFICA Then nVerif = nVerif + 1
    Next r
    For r = RAND_CFG_CAP + 1 To RAND_CFG_CAP + MAX_CFG
        If Len(Trim$(CStr(ws.Cells(r, C_CHEIE).Value))) > 0 And UCase$(Trim$(CStr(ws.Cells(r, C_APLIC).Value))) = "DA" Then
            nCfg = nCfg + 1
        End If
    Next r

    ' diferenta: pasii se adauga inainte de pasul la care s-a oprit robotul
    If insereazaLa > 0 Then
        If Not exista Then
            MsgBox "Sistemul " & sistem & " nu mai exista.", vbExclamation, "Robot SAP"
            Exit Sub
        End If
        If MsgBox("Adaug cei " & n & " pasi in foaia " & Setari.NumeFoaiePasi(sistem) & ", inainte de pasul " & insereazaLa & "?" & vbCrLf & vbCrLf & _
                  "Pasii de acum raman; de la pasul " & insereazaLa & " in jos se renumeroteaza." & vbCrLf & _
                  IIf(nVerif > 0, "- " & nVerif & " pasi sunt inca marcati VERIFICA" & vbCrLf, "") & vbCrLf & _
                  "Continui?", vbOKCancel + vbQuestion + vbDefaultButton2, "Robot SAP") <> vbOK Then Exit Sub
        On Error GoTo Eroare
        Application.ScreenUpdating = False
        EditorPasi.InsereazaPasi sistem, insereazaLa, pasi
        ws.Range(CEL_INSERARE).ClearContents
        ws.Range("N6").ClearContents
        Application.ScreenUpdating = True
        Interfata.ActualizeazaSigur
        Set wsP = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(sistem))
        If Not wsP Is Nothing Then
            wsP.Activate
            EditorPasi.ValideazaActiva
        End If
        MsgBox "Gata: " & n & " pasi adaugati in " & Setari.NumeFoaiePasi(sistem) & ", inainte de fostul pas " & insereazaLa & "." & vbCrLf & vbCrLf & _
               "Ruleaza in modul Test (sau Rulare cu poze) ca sa vezi ca trece.", vbInformation, "Robot SAP"
        Exit Sub
    End If

    If MsgBox("Aplic propunerea pentru sistemul " & sistem & "?" & vbCrLf & vbCrLf & _
              "- " & n & " pasi in foaia " & Setari.NumeFoaiePasi(sistem) & _
              IIf(exista, " (pasii de acum se inlocuiesc)", " (sistem nou, cu setarile lui " & IIf(model = FARA_MODEL, Setari.ProfilActiv(), model) & ")") & vbCrLf & _
              IIf(Len(formular) > 0, "- formularul " & formular & " va rula cu acesti pasi" & vbCrLf, "") & _
              "- " & nCfg & " setari in Config, coloana " & sistem & vbCrLf & _
              IIf(nVerif > 0, "- " & nVerif & " pasi sunt inca marcati VERIFICA" & vbCrLf, "") & vbCrLf & _
              "Continui?", vbOKCancel + vbQuestion + vbDefaultButton2, "Robot SAP") <> vbOK Then Exit Sub

    On Error GoTo Eroare
    Application.ScreenUpdating = False
    If Not exista Then Setari.ProfilNou sistem, IIf(model = FARA_MODEL, Setari.ProfilActiv(), model)
    Importa.ScriePasi sistem, pasi
    If Len(formular) > 0 Then Sabloane.LeagaSistem formular, sistem
    For r = RAND_CFG_CAP + 1 To RAND_CFG_CAP + MAX_CFG
        If Len(Trim$(CStr(ws.Cells(r, C_CHEIE).Value))) > 0 And UCase$(Trim$(CStr(ws.Cells(r, C_APLIC).Value))) = "DA" Then
            Setari.CfgSetPentruProfil Trim$(CStr(ws.Cells(r, C_CHEIE).Value)), sistem, Trim$(CStr(ws.Cells(r, C_VALOARE).Value))
        End If
    Next r
    Setari.InvalideazaCache
    Application.ScreenUpdating = True
    Interfata.ActualizeazaSigur

    Set wsP = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(sistem))
    If Not wsP Is Nothing Then
        wsP.Activate
        EditorPasi.ValideazaActiva
    End If
    MsgBox "Gata: pasii si setarile pentru " & sistem & " sunt aplicate." & vbCrLf & vbCrLf & _
           "Inainte de prima rulare reala:" & vbCrLf & _
           "1. verifica pasii marcati VERIFICA (in Observatii scrie de ce);" & vbCrLf & _
           "2. alege " & sistem & " in Panou si ruleaza in modul Test.", vbInformation, "Robot SAP"
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.ScreenUpdating = True
    MsgBox "Nu am putut aplica propunerea:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Sub CitesteEvenimente(ByVal ws As Worksheet, ByRef E() As Variant, ByRef nE As Long, ByRef dataInreg As Date)
    Dim v As Variant
    Dim ultim As Long, r As Long

    nE = 0
    dataInreg = Date
    ultim = ws.Cells(ws.Rows.Count, Inregistrare.I_NR).End(xlUp).Row
    If ultim <= Inregistrare.RAND_CAP_INREG Then Exit Sub
    v = ws.Range(ws.Cells(Inregistrare.RAND_CAP_INREG + 1, 1), ws.Cells(ultim, Inregistrare.I_CAPTURA)).Value
    nE = UBound(v, 1)
    ReDim E(1 To nE, 1 To InterpretorLogica.EV_NR_COL)
    For r = 1 To nE
        E(r, InterpretorLogica.EV_T) = v(r, Inregistrare.I_T)
        E(r, InterpretorLogica.EV_TIP) = v(r, Inregistrare.I_TIP)
        E(r, InterpretorLogica.EV_FER) = v(r, Inregistrare.I_FER)
        E(r, InterpretorLogica.EV_CLASA) = v(r, Inregistrare.I_CLASA)
        E(r, InterpretorLogica.EV_TITLU) = v(r, Inregistrare.I_TITLU)
        E(r, InterpretorLogica.EV_VAL) = v(r, Inregistrare.I_VAL)
        E(r, InterpretorLogica.EV_DET) = v(r, Inregistrare.I_DET)
        E(r, InterpretorLogica.EV_CAPTURA) = v(r, Inregistrare.I_CAPTURA)
    Next r
    If IsDate(v(1, Inregistrare.I_ORA)) Then dataInreg = Int(CDate(v(1, Inregistrare.I_ORA)))
    If IsNumeric(v(1, Inregistrare.I_ORA)) Then
        If CDbl(v(1, Inregistrare.I_ORA)) > 1 Then dataInreg = Int(CDbl(v(1, Inregistrare.I_ORA)))
    End If
End Sub

Private Sub ScriePropunerea(ByVal sistem As String, ByVal model As String, ByVal dataInreg As Date, ByVal rezumat As String, _
                            ByRef P As Variant, ByVal nP As Long, ByRef cfg As Variant, ByVal nCfg As Long, ByVal baza As String, _
                            ByVal formular As String)
    Dim ws As Worksheet
    Dim i As Long, c As Long, k As Long
    Dim rez() As Variant
    Dim d As Double
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set ws = Foi.FoaieSauNoua(FOAIE_PROPUNERE)
    ws.Cells.Clear
    FormateazaFoaie ws, sistem, model

    ws.Range("A6").Value = "Sistem:"
    ws.Range(CEL_SISTEM).Value = sistem
    ws.Range("C6").Value = "Model:"
    ws.Range(CEL_MODEL).Value = model
    ws.Range("E6").Value = "Inregistrare din:"
    ws.Range(CEL_DATA).Value = Format$(dataInreg, "dd.mm.yyyy")
    ws.Range(CEL_REZUMAT).Value = rezumat
    ws.Range("A6:G6").Font.Bold = True
    If Len(formular) > 0 Then
        ws.Range("K6").Value = "Formular:"
        ws.Range(CEL_FORMULAR).Value = formular
        ws.Range("K6:L6").Font.Bold = True
    End If

    ' setarile propuse
    For k = 1 To nCfg
        If k > MAX_CFG Then Exit For
        ws.Cells(RAND_CFG_CAP + k, C_CHEIE).Value = cfg(k, 1)
        ws.Cells(RAND_CFG_CAP + k, C_APLIC).Value = "DA"
        ws.Cells(RAND_CFG_CAP + k, C_VALOARE).Value = cfg(k, 2)
        ws.Cells(RAND_CFG_CAP + k, C_ACUM).Value = Setari.ValoarePentruProfil(CStr(cfg(k, 1)), baza)
        ws.Cells(RAND_CFG_CAP + k, C_DECE).Value = cfg(k, 3)
    Next k
    If nCfg = 0 Then
        ws.Cells(RAND_CFG_CAP + 1, C_CHEIE).Value = "(nimic de schimbat: setarile de acum se potrivesc cu ce s-a vazut)"
        ws.Cells(RAND_CFG_CAP + 1, C_CHEIE).Font.Italic = True
    End If

    ' pasii propusi
    If nP > 0 Then
        ReDim rez(1 To nP, 1 To NR_COL_PROP)
        For i = 1 To nP
            For c = 1 To 10
                rez(i, c) = P(i, c)
            Next c
            rez(i, C_SURSA) = P(i, InterpretorLogica.ST_SURSA)
            rez(i, C_VERIF) = P(i, InterpretorLogica.ST_VERIF)
            d = NumarSigur(P(i, InterpretorLogica.ST_DURATA))
            If d > 0 Then rez(i, C_DURATA) = d Else rez(i, C_DURATA) = ""
            d = NumarSigur(P(i, InterpretorLogica.ST_INTARZIERE))
            If d > 0 Then rez(i, C_INTARZIERE) = d Else rez(i, C_INTARZIERE) = ""
            rez(i, C_VAZUT) = P(i, InterpretorLogica.ST_VAZUT)
            rez(i, C_CAPTURA) = P(i, InterpretorLogica.ST_CAPTURA)
        Next i
        ws.Cells(RAND_PASI_CAP + 1, 1).Resize(nP, NR_COL_PROP).Value = rez
        ws.Range(ws.Cells(RAND_PASI_CAP + 1, 10), ws.Cells(RAND_PASI_CAP + nP, 10)).WrapText = True
    End If

    Application.ScreenUpdating = ecran
    ws.Activate
    ws.Cells(RAND_PASI_CAP + 1, 1).Select
End Sub

Private Sub FormateazaFoaie(ByVal ws As Worksheet, ByVal sistem As String, ByVal model As String)
    Dim zona As Range
    Dim latimi As Variant
    Dim c As Long

    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 9
        .Font.Color = CUL_TEXT
        .VerticalAlignment = xlTop
    End With
    Tema.Banner ws, NR_COL_PROP, "PROPUNERE  -  pasi pentru " & sistem, _
        IIf(model = FARA_MODEL, "Fara model: pasii vin doar din inregistrare", "Comparata cu " & model) & _
        ". Galben = de verificat (Observatii spune de ce), verde = pas nou, " & _
        "taiat = dezactivat (nu apare in inregistrare). Poti corecta aici, apoi apasa Aplica."

    latimi = Array(6, 7, 16, 9, 28, 20, 30, 10, 9, 70, 12, 10, 9, 9, 46, 30)
    For c = 1 To NR_COL_PROP
        ws.Columns(c).ColumnWidth = latimi(c - 1)
    Next c

    ws.Cells(RAND_CFG_CAP - 1, 1).Value = "SETARI PROPUSE  (in Config, coloana " & sistem & "; Aplic = NU ca sa sari una)"
    ws.Cells(RAND_CFG_CAP - 1, 1).Font.Bold = True
    ws.Cells(RAND_CFG_CAP - 1, 1).Font.Color = CUL_NAVY
    ws.Cells(RAND_CFG_CAP, C_CHEIE).Resize(1, 5).Value = Array("Cheie", "Aplic", "Valoare propusa", "Acum", "De ce")
    Tema.CapTabel ws.Range(ws.Cells(RAND_CFG_CAP, C_CHEIE), ws.Cells(RAND_CFG_CAP, C_DECE))
    With ws.Range(ws.Cells(RAND_CFG_CAP + 1, C_APLIC), ws.Cells(RAND_CFG_CAP + MAX_CFG, C_APLIC)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="DA,NU"
    End With
    ws.Range(ws.Cells(RAND_CFG_CAP + 1, C_VALOARE), ws.Cells(RAND_CFG_CAP + MAX_CFG, C_ACUM)).NumberFormat = "@"

    ws.Cells(RAND_PASI_CAP - 1, 1).Value = "PASII PROPUSI  (intra in " & Setari.NumeFoaiePasi(sistem) & " la Aplica; primele 10 coloane)"
    ws.Cells(RAND_PASI_CAP - 1, 1).Font.Bold = True
    ws.Cells(RAND_PASI_CAP - 1, 1).Font.Color = CUL_NAVY
    ws.Cells(RAND_PASI_CAP, 1).Resize(1, NR_COL_PROP).Value = _
        Array("Nr", "Activ", "Bloc", "Fereastra", "Titlu contine", "Actiune", "Valoare", "Creeaza", "Timeout sec", _
              "Observatii", "Sursa", "Verifica", "SAP a lucrat (s)", "Fereastra dupa (s)", "Vazut in inregistrare", "Captura")
    Tema.CapTabel ws.Range(ws.Cells(RAND_PASI_CAP, 1), ws.Cells(RAND_PASI_CAP, NR_COL_PROP))
    ws.Range(ws.Cells(RAND_PASI_CAP, 1), ws.Cells(RAND_PASI_CAP, NR_COL_PROP)).WrapText = True
    ws.Range(ws.Cells(RAND_PASI_CAP + 1, 5), ws.Cells(ws.Rows.Count, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(RAND_PASI_CAP + 1, 7), ws.Cells(ws.Rows.Count, 7)).NumberFormat = "@"

    Set zona = ws.Range(ws.Cells(RAND_PASI_CAP + 1, 1), ws.Cells(ws.Rows.Count, NR_COL_PROP))
    Tema.RegulaCF zona, "=$L20=""VERIFICA""", CUL_FUNDAL_AMBRA, CUL_AMBRA_TEXT, False, False, True
    Tema.RegulaCF zona, "=$B20=""NU""", -1, CUL_SLATE, False, True, True
    Tema.RegulaCF zona, "=$K20=""inregistrare""", CUL_FUNDAL_VERDE, CUL_VERDE_TEXT, False, False, True

    Tema.ButonBara ws, "btnPropAplica", Sym(10004) & "Aplica", "Interpretor.Aplica", 0, 132, CUL_VERDE, CUL_ALB
    Tema.ButonBara ws, "btnPropReinterpreteaza", Sym(8635) & "Reinterpreteaza", "Interpretor.Reinterpreteaza", 1, 132, CUL_ACCENT, CUL_ALB
    Tema.ButonBara ws, "btnPropInregistrare", Sym(9679) & "Inregistrarea", "Interpretor.ArataInregistrarea", 2, 132, CUL_GRI, CUL_TEXT
    Tema.ButonBara ws, "btnPropPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 3, 132, CUL_NAVY, CUL_ALB
    Tema.ButonBara ws, "btnPropArhiva", Sym(9993) & "Arhiva pentru Claude", "Inregistrare.ArhivaPentruClaude", 4, 150, CUL_VERDE, CUL_ALB

    ws.Tab.Color = CUL_VERDE
    Tema.AspectFereastra ws, 5, 0
End Sub

Private Function ProfilExista(ByVal nume As String) As Boolean
    Dim p As Variant

    For Each p In Setari.Profile()
        If StrComp(CStr(p), nume, vbTextCompare) = 0 Then
            ProfilExista = True
            Exit Function
        End If
    Next p
End Function

Private Function ListaProfile() As String
    Dim p As Variant

    For Each p In Setari.Profile()
        ListaProfile = ListaProfile & IIf(Len(ListaProfile) > 0, ", ", "") & CStr(p)
    Next p
End Function

' Primul sistem diferit de cel dat (modelul implicit).
Private Function PrimulAltProfil(ByVal nume As String) As String
    Dim p As Variant

    For Each p In Setari.Profile()
        If StrComp(CStr(p), nume, vbTextCompare) <> 0 Then
            PrimulAltProfil = CStr(p)
            Exit Function
        End If
    Next p
    PrimulAltProfil = nume
End Function

Private Function ValoareDinPropunere(ByVal celula As String, ByVal implicit As String) As String
    Dim ws As Worksheet

    ValoareDinPropunere = implicit
    Set ws = Foi.FoaieDupaNume(FOAIE_PROPUNERE)
    If ws Is Nothing Then Exit Function
    If Len(Trim$(CStr(ws.Range(celula).Value))) > 0 Then ValoareDinPropunere = Trim$(CStr(ws.Range(celula).Value))
End Function

Private Function FisierIntrareAcum() As String
    On Error Resume Next
    FisierIntrareAcum = Fisier.CaleIntrare()
End Function

Private Function NumarSigur(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        If Len(Trim$(CStr(v))) > 0 Then NumarSigur = CDbl(v)
    End If
End Function
