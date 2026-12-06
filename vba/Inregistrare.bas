Attribute VB_Name = "Inregistrare"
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
'  Inregistrare - "Invata sistem nou": noteaza ce faci de mana in SAP,
'  ca robotul sa-si propuna singur pasii si setarile (vezi Interpretor).
'
'  Noteaza in foaia "Inregistrare", cu secunda de la pornire:
'   - fiecare fereastra SAP ajunsa in fata: clasa, titlu, SAP sau POPUP;
'   - fiecare tasta apasata intr-o fereastra SAP (TAB, ENTER, F3, CTRL+/...)
'     si cat a fost tinuta; literele tastate se strang intr-un TEXT;
'   - Ctrl+V cu textul din clipboard, si ce se copiaza in clipboard;
'   - click-urile cu mouse-ul: pozitia si o poza a ferestrei SAP intregi (cu
'     popup-ul deasupra), cu un cerc rosu unde ai dat click. Robotul repeta doar
'     taste: din poze se scriu tastele (Arhiva pentru Claude);
'   - cat lucreaza SAP dupa o tasta: ecranul se schimba sau arata clepsidra
'     (schimbarile facute doar de mouse, cand il misti peste SAP, nu conteaza);
'   - exporturile deschise in Excel;
'   - capturi de ecran ale ferestrei SAP (CapturiInregistrare = DA): la click-uri,
'     la taste, la ferestre noi si cand termina SAP, intr-un dosar si o arhiva .zip.
'  "Invata diferenta": dupa ce robotul s-a oprit la un pas, inregistreaza doar
'  bucata facuta de mana (cu poze) si propune pasii de adaugat inainte de pas.
'  "Invata SAP UI nou" (v3.10): aceeasi inregistrare, mereu cu poze si cu o poza
'  la fiecare tasta (si TAB-urile repetate), pentru harta ecranelor SAP (campuri,
'  tab-uri, popup-uri, scurtaturi). Nu propune pasi: la oprire face direct arhiva.
'  Paginile din browser (Edge, Chrome) cu titlul din WebTitluContine (de ex.
'  tichetele CSM/FSM) se noteaza ca SAP: fereastra "WEB", click-uri, taste, poze.
'  In alte programe noteaza doar ca ai trecut acolo (fara titlu, fara taste).
'  In ferestrele de logare (Log On, parola) nu noteaza literele tastate.
'
'  Doar citeste: nu trimite nicio tasta si nu atinge SAP-ul.
'  Oprire: butonul "Stop inregistrare" (Panou sau foaia Inregistrare),
'  tasta Pause, sau singura dupa 60 de minute.
' =====================================================================

Private Declare PtrSafe Function GetKeyboardLayout Lib "user32" (ByVal idThread As Long) As LongPtr
Private Declare PtrSafe Function ToUnicodeEx Lib "user32" (ByVal wVirtKey As Long, ByVal wScanCode As Long, _
    ByRef lpKeyState As Byte, ByVal pwszBuff As LongPtr, ByVal cchBuff As Long, ByVal wFlags As Long, _
    ByVal dwhkl As LongPtr) As Long
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, _
    ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function QueryFullProcessImageNameW Lib "kernel32" (ByVal hProcess As LongPtr, ByVal dwFlags As Long, _
    ByVal lpExeName As LongPtr, ByRef lpdwSize As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long

Public Const FOAIE_INREG As String = "Inregistrare"
Public Const RAND_CAP_INREG As Long = 6
' coloanele foii (le citeste Interpretor)
Public Const I_NR As Long = 1
Public Const I_T As Long = 2          ' secunde de la pornire
Public Const I_ORA As Long = 3
Public Const I_TIP As Long = 4        ' FEREASTRA TASTA TEXT LIPIRE COPIERE CLICK ACTIVITATE EXCEL ALTA START STOP
Public Const I_FER As Long = 5        ' SAP / POPUP / EXCEL / ALT
Public Const I_CLASA As Long = 6
Public Const I_TITLU As Long = 7
Public Const I_VAL As Long = 8        ' tasta, textul, pozitia click-ului
Public Const I_DET As Long = 9        ' TASTA: cat a fost tinuta (ms); ACTIVITATE: secunda de inceput
Public Const I_NR_COL As Long = 9     ' coloanele unui eveniment
Public Const I_CAPTURA As Long = 10   ' numele capturii de ecran (daca s-a facut)
Private Const I_COL_FOAIE As Long = 10
Private Const CEL_DOSAR As String = "L2"   ' dosarul cu capturile acestei inregistrari
Private Const CEL_FISIER As String = "M2"  ' fisierul de intrare ales cand a pornit inregistrarea
Private Const CEL_ARHIVA As String = "L4"  ' dosarul arhivei (la o diferenta dupa o rulare cu poze: dosarul rularii)
' "Invata diferenta": eticheta in coloana N, valoarea in coloana O, randurile 2-7
Private Const RAND_DIF As Long = 2
Private Const COL_DIF As Long = 15         ' O

Private Const GW_OWNER As Long = 4
Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000
Private Const DURATA_MAX_SEC As Double = 3600
Private Const PAS_MS As Long = 10                  ' cat de des citeste tastele
Private Const PAS_ECRAN_SEC As Double = 0.2        ' cat de des compara ecranul
Private Const PAS_TITLU_SEC As Double = 0.1        ' cat de des citeste titlul ferestrei din fata
Private Const LINISTE_ACTIVITATE As Double = 0.4   ' s fara schimbare = SAP s-a oprit din lucru
Private Const PAUZA_TEXT_SEC As Double = 3         ' dupa atata pauza, textul tastat se scrie in foaie
Private Const VK_LBUTTON As Long = 1
Private Const VK_RBUTTON As Long = 2
Private Const VK_SHIFT As Long = 16
Private Const VK_CONTROL As Long = 17
Private Const VK_MENU As Long = 18
Private Const VK_PAUSE As Long = 19
Private Const VK_CAPITAL As Long = 20
Private Const VK_LWIN As Long = 91
Private Const VK_RWIN As Long = 92

Private mRuleaza As Boolean
Private mOprit As Boolean
Private mWs As Worksheet
Private mRand As Long
Private mNr As Long
Private mT0 As Double

' fereastra din fata
Private mH As LongPtr
Private mTitlu As String
Private mClasa As String
Private mTip As String              ' SAP / POPUP / EXCEL / ALT / ""
Private mHkl As LongPtr             ' layoutul de tastatura al ferestrei SAP
Private mTipAnterior As String      ' ce era in fata inainte (pentru click-ul de activare)
Private mTSchimbare As Double       ' cand s-a schimbat fereastra din fata

' taste
Private mDeCitit() As Long
Private mJos(0 To 255) As Boolean
Private mTJos(0 To 255) As Double
Private mRandTasta(0 To 255) As Long

' textul tastat, strans pana la urmatoarea tasta speciala
Private mText As String
Private mTextT0 As Double
Private mTextTUltim As Double
Private mTextAscuns As Boolean
' Lista de istoric a SAP (TypeAheadPopup) peste camp: nu e o fereastra noua,
' tastele merg tot in campul SAP. O notez la textul in timpul caruia a aparut.
Private mListaDeschisa As Boolean
Private mTextCuLista As Boolean
Private mNListe As Long
Public Const DET_LISTA_ISTORIC As String = "lista de istoric"

' cat lucreaza SAP: comparatia ecranului
Private mBaza() As Long
Private mBazaW As Long
Private mBazaH As Long
Private mBazaHwnd As LongPtr
Private mInAct As Boolean
Private mActStart As Double
Private mActUltim As Double
Private mMouseX As Long
Private mMouseY As Long

' clipboard
Private mSecventa As Long
Private mClip As String

' capturi de ecran (vezi Capturi)
Private mCapturi As Boolean
Private mDosar As String
Private mCapFerRand As Long         ' fereastra noua: o fotografiez dupa ce se aseaza
Private mCapFerT As Double
Private mUltimaCapTasta As String
Private mUltimaCapT As Double

' "Invata diferenta"
Private mDiferenta As Boolean       ' inregistrarea curenta e o diferenta
Private mDifCeruta As Boolean       ' ceruta de Flux, porneste cu Application.OnTime
Private mDifSistem As String
Private mDifPas As Long
Private mDifBloc As String
Private mDifFer As String
Private mDifTitlu As String
Private mDifEroare As String
Private mDifDosarRulare As String   ' dosarul pozelor rularii (rulare cu poze), sau ""
Private mDosarArhiva As String
Private mUI As Boolean              ' "Invata SAP UI nou": doar poze si taste, pentru harta ecranelor

' statistici
Private mNFerestre As Long
Private mNTaste As Long
Private mNClick As Long

' ---------------------------------------------------------------------
'  Butonul "Invata sistem nou" (Panou).
' ---------------------------------------------------------------------
Public Sub Porneste()
    Dim formular As String

    If mRuleaza Then Exit Sub
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza. Opreste-l intai.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    formular = MesajFormular()
    If MsgBox("INVATA SISTEM NOU" & vbCrLf & vbCrLf & _
              "Dupa OK, treci in SAP si parcurge tot fluxul de mana, cum iti e comod:" & vbCrLf & _
              "  - cu mouse-ul (click-uri), iar de la tastatura doar ce scrii: valori, tranzactii, Enter;" & vbCrLf & _
              "  - la fiecare click se face o poza a ferestrei SAP intregi (cu popup-ul deasupra), " & _
              "cu un cerc rosu unde ai dat click;" & vbCrLf & _
              "  - la fiecare ecran asteapta sa termine SAP, ca de obicei." & vbCrLf & _
              "Se noteaza si paginile de tichete din browser (Config: WebTitluContine, de ex. CSM/FSM)." & vbCrLf & vbCrLf & _
              "Robotul repeta doar taste: din poze, taste si timpi se scriu pasii. La sfarsit trimite " & _
              "arhiva (""Arhiva pentru Claude"")." & vbCrLf & vbCrLf & _
              "Se noteaza ferestrele, click-urile, tastele si textul tastat, doar in SAP si in paginile de tichete. " & _
              "Nu te loga si nu scrie parole cat ruleaza inregistrarea." & vbCrLf & vbCrLf & _
              "Oprire: butonul ""Stop inregistrare"" sau tasta Pause. Se opreste singura dupa 60 de minute." & vbCrLf & _
              "Inregistrarea noua o inlocuieste pe cea veche." & formular, _
              vbOKCancel + vbInformation, "Robot SAP") <> vbOK Then Exit Sub
    mDiferenta = False
    mUI = False
    Inregistreaza
End Sub

' ---------------------------------------------------------------------
'  "Invata SAP UI nou": robotul invata cum arata ecranele SAP (pentru harta
'  ecranelor: ce camp e unde, in ce ordine ajunge cursorul cu TAB, ce tab-uri si
'  popup-uri are ecranul, ce scurtaturi duc acolo). Inregistreaza ca "Invata
'  sistem nou", mereu cu poze, cu o poza la fiecare tasta; la oprire face arhiva.
' ---------------------------------------------------------------------
Public Sub PornesteUI()
    If mRuleaza Then Exit Sub
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza. Opreste-l intai.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    If MsgBox("INVATA SAP UI NOU  -  sistemul " & Setari.ProfilActivSigur() & vbCrLf & vbCrLf & _
              "Robotul invata cum arata ecranele SAP, pentru harta ecranelor: ce camp e unde, unde intra fiecare " & _
              "valoare si ce scurtaturi duc acolo." & vbCrLf & vbCrLf & _
              "Dupa OK, treci in SAP si arata-i ecranele, pe rand:" & vbCrLf & _
              "  - deschide tranzactia (de ex. VA01) si treci cu TAB prin campuri, in ordine, cate unul " & _
              "(rar, ca sa se vada in poze unde e cursorul);" & vbCrLf & _
              "  - deschide fiecare tab al ecranului (Ctrl+Tab sau click) si popup-urile lui;" & vbCrLf & _
              "  - foloseste scurtaturile obisnuite (Enter, F3, Ctrl+S, meniurile cu Alt);" & vbCrLf & _
              "  - nu trebuie sa salvezi nimic in SAP: poti iesi cu F3, fara salvare." & vbCrLf & vbCrLf & _
              "La fiecare tasta, click (cu cerc rosu) si fereastra noua se face o poza a ferestrei SAP intregi, " & _
              "cu popup-ul deasupra, ca la Invata sistem nou." & vbCrLf & vbCrLf & _
              "Nu te loga si nu scrie parole cat ruleaza. Oprire: Stop inregistrare sau tasta Pause; se opreste " & _
              "singura dupa 60 de minute. La sfarsit robotul face arhiva cu pozele (Arhiva pentru Claude): din ea " & _
              "se face harta ecranelor." & vbCrLf & _
              "Inregistrarea noua o inlocuieste pe cea veche (foaia Inregistrare).", _
              vbOKCancel + vbInformation, "Robot SAP") <> vbOK Then Exit Sub
    mDiferenta = False
    mUI = True
    Inregistreaza
End Sub

' ---------------------------------------------------------------------
'  "Invata diferenta": robotul s-a oprit la un pas (o fereastra noua, alt
'  ecran). Flux cere inregistrarea; ea porneste dupa mesajul de oprire
'  (Application.OnTime) si noteaza doar ce faci de mana, cu poze.
' ---------------------------------------------------------------------
Public Sub PregatesteDiferenta(ByVal sistem As String, ByVal nrPas As Long, ByVal bloc As String, ByVal fer As String, _
                               ByVal titlu As String, ByVal eroare As String, ByVal dosarRulare As String)
    mDifSistem = sistem
    mDifPas = nrPas
    mDifBloc = bloc
    mDifFer = fer
    mDifTitlu = titlu
    mDifEroare = eroare
    mDifDosarRulare = dosarRulare
    mDifCeruta = True
End Sub

Public Sub PornesteDiferentaAmanata()
    If Not mDifCeruta Then Exit Sub
    mDifCeruta = False
    If mRuleaza Or Flux.InRulare Then Exit Sub
    If MsgBox("INVATA DIFERENTA  -  pasul " & mDifPas & ", sistemul " & mDifSistem & vbCrLf & vbCrLf & _
              "Robotul s-a oprit: " & Left$(mDifEroare, 400) & vbCrLf & vbCrLf & _
              "Dupa OK, treci in SAP si fa de mana, cum iti e comod (click-uri si tastatura), ce trebuia facut ca sa ajungi " & _
              "la ecranul pe care il astepta pasul " & mDifPas & IIf(Len(mDifTitlu) > 0, " ('" & mDifTitlu & "')", "") & ". " & _
              "De exemplu: inchizi fereastra noua, completezi ce cere, apesi OK." & vbCrLf & vbCrLf & _
              "Apoi apasa tasta Pause (sau Stop inregistrare). Robotul noteaza tot, cu poze, si iti propune pasii " & _
              "de adaugat inainte de pasul " & mDifPas & ".", vbOKCancel + vbInformation, "Robot SAP") <> vbOK Then Exit Sub
    mDiferenta = True
    mUI = False
    Inregistreaza
End Sub

' Diferenta inregistrata (citita din foaie, merge si dupa redeschiderea fisierului).
Public Function ContextDiferenta(ByRef nrPas As Long, ByRef sistem As String, ByRef bloc As String, ByRef fer As String, _
                                 ByRef titlu As String, ByRef eroare As String) As Boolean
    Dim ws As Worksheet

    Set ws = Foi.FoaieDupaNume(FOAIE_INREG)
    If ws Is Nothing Then Exit Function
    If Not IsNumeric(ws.Cells(RAND_DIF, COL_DIF).Value) Then Exit Function
    If Len(Trim$(CStr(ws.Cells(RAND_DIF, COL_DIF).Value))) = 0 Then Exit Function
    nrPas = CLng(ws.Cells(RAND_DIF, COL_DIF).Value)
    sistem = Trim$(CStr(ws.Cells(RAND_DIF + 1, COL_DIF).Value))
    bloc = Trim$(CStr(ws.Cells(RAND_DIF + 2, COL_DIF).Value))
    fer = Trim$(CStr(ws.Cells(RAND_DIF + 3, COL_DIF).Value))
    titlu = Trim$(CStr(ws.Cells(RAND_DIF + 4, COL_DIF).Value))
    eroare = Trim$(CStr(ws.Cells(RAND_DIF + 5, COL_DIF).Value))
    ContextDiferenta = (nrPas > 0 And Len(sistem) > 0)
End Function

' Bucla inregistrarii (Invata sistem nou si Invata diferenta).
Private Sub Inregistreaza()
    Dim t As Double, tTitlu As Double, tEcran As Double, tStare As Double
    Dim motiv As String
    Dim nrErr As Long, descr As String

    On Error GoTo Eroare
    Pregateste
    mRuleaza = True
    mOprit = False
    motiv = "60 de minute"
    If mDiferenta Then
        Interfata.Stare "Invat diferenta la pasul " & mDifPas & ": fa de mana in SAP ce trebuia facut. Oprire: tasta Pause sau Stop inregistrare."
    ElseIf mUI Then
        Interfata.Stare "Invat SAP UI: arata-mi ecranele (TAB prin campuri, tab-urile, popup-urile). Oprire: Stop inregistrare sau tasta Pause."
    Else
        Interfata.Stare "Inregistrare pornita: parcurge fluxul in SAP. Oprire: Stop inregistrare sau tasta Pause."
    End If

    Do
        If mOprit Then
            motiv = "butonul Stop"
            Exit Do
        End If
        If (GetAsyncKeyState(VK_PAUSE) And &H8000) <> 0 Then
            motiv = "tasta Pause"
            Exit Do
        End If

        t = Cronometru() - mT0
        If GetForegroundWindow() <> mH Or t - tTitlu >= PAS_TITLU_SEC Then
            CitesteFereastra t
            tTitlu = t
        End If
        CitesteTaste t
        If t - tEcran >= PAS_ECRAN_SEC Then
            CitesteEcran t
            CitesteClipboard t
            tEcran = t
        End If
        If mCapFerRand > 0 Then
            If (t - mCapFerT >= 0.6 And Not mInAct) Or t - mCapFerT >= 3 Then
                CapteazaLa mCapFerRand, "FEREASTRA"
                mCapFerRand = 0
            End If
        End If
        If Len(mText) > 0 And t - mTextTUltim > PAUZA_TEXT_SEC Then ScrieText
        If t - tStare >= 1 Then
            Application.StatusBar = "Robot SAP: inregistrez  " & Format$(t / 86400#, "nn:ss") & "  |  " & _
                                    mNFerestre & " ferestre, " & mNTaste & " taste, " & mNClick & " click-uri, " & _
                                    Capturi.NrCapturi() & " capturi  |  oprire: Stop inregistrare sau Pause"
            tStare = t
        End If

        DoEvents
        Sleep PAS_MS
    Loop While t < DURATA_MAX_SEC

    Termina motiv
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    mRuleaza = False
    Application.StatusBar = False
    Interfata.StareFinala "Inregistrarea s-a oprit cu eroare: " & descr, False
    MsgBox "Inregistrarea s-a oprit cu eroare:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

' Butonul "Stop inregistrare".
Public Sub Opreste()
    If mRuleaza Then mOprit = True
End Sub

Public Function InRulare() As Boolean
    InRulare = mRuleaza
End Function

' ---------------------------------------------------------------------
'  Pornire si oprire
' ---------------------------------------------------------------------
Private Sub Pregateste()
    Dim i As Long, ultim As Long
    Dim lista As Variant

    Set mWs = AsiguraFoaie()
    ultim = mWs.Cells(mWs.Rows.Count, I_NR).End(xlUp).Row
    If ultim > RAND_CAP_INREG Then
        mWs.Range(mWs.Cells(RAND_CAP_INREG + 1, 1), mWs.Cells(ultim, I_COL_FOAIE)).ClearContents
    End If
    mRand = RAND_CAP_INREG
    mNr = 0

    ' capturi de ecran: un dosar nou pentru fiecare inregistrare (la SAP UI mereu: pozele sunt rostul ei)
    mCapturi = mUI Or Setari.CfgBoolOptional("CapturiInregistrare", True)
    mDosar = ""
    mDosarArhiva = ""
    If mCapturi Then
        If mDiferenta And Len(mDifDosarRulare) > 0 Then
            ' dupa o rulare cu poze: in dosarul ei, ca arhiva sa aiba si rularea, si ce ai facut de mana
            mDosar = mDifDosarRulare & "\diferenta_" & Format$(Now, "hhnnss")
            mDosarArhiva = mDifDosarRulare
        Else
            mDosar = Fisier.DosarDownloads() & "\Robot SAP inregistrari\" & Format$(Now, "yyyy-mm-dd_hhnnss") & _
                     IIf(mDiferenta, "_diferenta", IIf(mUI, "_SAP_UI", ""))
            mDosarArhiva = mDosar
        End If
        mCapturi = Capturi.Initializeaza(mDosar)
        If Not mCapturi Then
            If mUI Then Err.Raise ERR_CONFIG, "Inregistrare", "Nu pot salva pozele in " & mDosar & ". Fara poze, Invata SAP UI nu are rost."
            mDosar = ""
            mDosarArhiva = ""
        End If
    End If
    mWs.Range(CEL_DOSAR).Value = mDosar
    mWs.Range(CEL_ARHIVA).Value = mDosarArhiva
    mWs.Range(CEL_FISIER).Value = FisierIntrareAcum()
    ScrieContextDiferenta
    mCapFerRand = 0
    mUltimaCapTasta = ""
    mUltimaCapT = 0

    ' tastele urmarite: mouse, navigare, litere, cifre, semne, F1-F24
    lista = Array(1, 2, 8, 9, 13, 27, 32, 33, 34, 35, 36, 37, 38, 39, 40, 45, 46, _
                  186, 187, 188, 189, 190, 191, 192, 219, 220, 221, 222, 223, 226)
    ReDim mDeCitit(0 To UBound(lista) + 36 + 16 + 24)
    For i = 0 To UBound(lista)
        mDeCitit(i) = lista(i)
    Next i
    For i = 0 To 35                                 ' 0-9, A-Z
        mDeCitit(UBound(lista) + 1 + i) = IIf(i < 10, 48 + i, 65 + i - 10)
    Next i
    For i = 0 To 15                                 ' tastatura numerica
        mDeCitit(UBound(lista) + 37 + i) = 96 + i
    Next i
    For i = 0 To 23                                 ' F1-F24
        mDeCitit(UBound(lista) + 53 + i) = 112 + i
    Next i
    ' starea de acum (si golesc "apasata de la ultima citire")
    For i = LBound(mDeCitit) To UBound(mDeCitit)
        mJos(mDeCitit(i)) = ((GetAsyncKeyState(mDeCitit(i)) And &H8000) <> 0)
        mRandTasta(mDeCitit(i)) = 0
    Next i

    mH = 0
    mTitlu = ""
    mClasa = ""
    mTip = ""
    mHkl = GetKeyboardLayout(0)
    mTipAnterior = ""
    mTSchimbare = 0
    mText = ""
    mInAct = False
    mBazaHwnd = 0
    mNFerestre = 0
    mNTaste = 0
    mNClick = 0
    mListaDeschisa = False
    mTextCuLista = False
    mNListe = 0
    mSecventa = GetClipboardSequenceNumber()
    mClip = ""
    On Error Resume Next
    mClip = Clipboard.Citeste()
    On Error GoTo 0

    mT0 = Cronometru()
    Scrie 0, "START", "", "", "", "Excel " & Application.Version, ""
End Sub

Private Sub Termina(ByVal motiv As String)
    Dim t As Double

    t = Cronometru() - mT0
    ScrieText
    ScrieActivitate
    Scrie t, "STOP", "", "", "", motiv, ""
    mRuleaza = False
    Capturi.Inchide
    Application.StatusBar = False
    Interfata.StareFinala "Inregistrare oprita (" & motiv & "): " & mNFerestre & " ferestre, " & mNTaste & " taste.", True

    On Error Resume Next
    mWs.Activate
    mWs.Cells(mRand, 1).Select
    On Error GoTo 0

    If mUI Then
        TerminaUI motiv, t
        Exit Sub
    End If

    If mDiferenta Then
        If MsgBox("Diferenta inregistrata (" & motiv & "): " & mNFerestre & " ferestre SAP, " & mNTaste & " taste, " & _
                  mNClick & " click-uri, " & Capturi.NrCapturi() & " capturi." & vbCrLf & vbCrLf & _
                  "O transform acum in pasi de adaugat inainte de pasul " & mDifPas & " (foaia Propunere)?" & vbCrLf & vbCrLf & _
                  "Robotul repeta doar taste: daca ai folosit click-uri, trimite arhiva (Arhiva pentru Claude) " & _
                  "si primesti pasii cu taste.", vbYesNo + vbQuestion, "Robot SAP") = vbYes Then
            Interpretor.InterpreteazaDiferenta              ' face si arhiva, la sfarsit
        ElseIf Len(mDosar) > 0 Then
            ArhivaPentruClaude
        End If
        Exit Sub
    End If

    If MsgBox("Inregistrare oprita (" & motiv & ")." & vbCrLf & _
              mNFerestre & " ferestre SAP, " & mNTaste & " taste, " & mNClick & " click-uri, " & _
              Capturi.NrCapturi() & " capturi, in " & Format$(t / 86400#, "nn:ss") & "." & vbCrLf & vbCrLf & _
              IIf(mNListe > 0, "Lista de istoric a SAP a aparut de " & mNListe & " ori sub campuri. Robotul trece de ea, " & _
                               "dar merge mai sigur fara ea: SAP GUI > Options > Local Data > History > Off." & vbCrLf & vbCrLf, "") & _
              "O interpretez acum? Robotul compara ce ai facut cu pasii unui sistem care merge " & _
              "si iti propune pasii si setarile pentru sistemul nou.", _
              vbYesNo + vbQuestion, "Robot SAP") = vbYes Then
        Interpretor.InterpreteazaInregistrarea          ' face si arhiva, la sfarsit
    ElseIf Len(mDosar) > 0 Then
        ArhivaPentruClaude
    End If
End Sub

' Sfarsitul inregistrarii SAP UI: arhiva cu pozele, foaia Inregistrare si pasii sistemului
' activ (text), fara foaia Propunere (nu e o propunere de pasi).
Private Sub TerminaUI(ByVal motiv As String, ByVal t As Double)
    Dim zip As String, sistem As String, rezumat As String

    rezumat = mNFerestre & " ferestre, " & mNTaste & " taste, " & mNClick & " click-uri, " & Capturi.NrCapturi() & _
              " poze, in " & Format$(t / 86400#, "nn:ss")
    If Len(mDosar) = 0 Then
        MsgBox "Invatare SAP UI oprita (" & motiv & "): " & rezumat & "." & vbCrLf & "Nu am putut salva pozele.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    On Error Resume Next
    sistem = Setari.ProfilActivSigur()
    Capturi.ExportaFoaieDeLa FOAIE_INREG, mDosar & "\inregistrare.txt", 0, 1
    If Len(sistem) > 0 Then
        If Not Foi.FoaieDupaNume(Setari.NumeFoaiePasi(sistem)) Is Nothing Then
            Capturi.ExportaFoaieDeLa Setari.NumeFoaiePasi(sistem), mDosar & "\pasi_" & sistem & ".txt", 0, 1
        End If
    End If
    On Error GoTo 0
    Application.StatusBar = "Robot SAP: fac arhiva cu pozele..."
    zip = Capturi.Arhiveaza(mDosar, False)
    Application.StatusBar = False
    If Len(zip) = 0 Then
        MsgBox "Invatare SAP UI oprita (" & motiv & "): " & rezumat & "." & vbCrLf & vbCrLf & _
               "Windows n-a putut face arhiva. Pozele sunt in dosarul:" & vbCrLf & mDosar & vbCrLf & vbCrLf & _
               "Il poti arhiva tu: click dreapta > Trimite la > Folder comprimat (zip).", vbExclamation, "Robot SAP"
        Capturi.ArataInExplorer mDosar
        Exit Sub
    End If
    MsgBox "Invatare SAP UI oprita (" & motiv & "): " & rezumat & "." & vbCrLf & vbCrLf & _
           "Arhiva e gata:" & vbCrLf & zip & vbCrLf & vbCrLf & _
           "Are pozele, tastele (foaia Inregistrare) si pasii sistemului " & sistem & ". O deschid in Explorer: " & _
           "trimite-o in conversatie si din ea se face harta ecranelor.", vbInformation, "Robot SAP"
    Capturi.ArataInExplorer zip
End Sub

' ---------------------------------------------------------------------
'  Arhiva cu capturile si cu foile Inregistrare si Propunere (text),
'  ca s-o poti trimite pentru interpretare. Intoarce calea .zip.
' ---------------------------------------------------------------------
Public Function FaArhiva() As String
    Dim dosar As String

    dosar = DosarDeArhivat()
    If Len(dosar) = 0 Then Exit Function
    Application.StatusBar = "Robot SAP: fac arhiva cu capturile..."
    FaArhiva = Capturi.Arhiveaza(dosar)
    Application.StatusBar = False
End Function

' Butonul "Arhiva pentru Claude".
Public Sub ArhivaPentruClaude()
    Dim zip As String, dosar As String

    If mRuleaza Then
        MsgBox "Opreste intai inregistrarea.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    dosar = DosarCapturi()
    If Len(dosar) = 0 Then
        MsgBox "Inregistrarea asta nu are capturi de ecran (CapturiInregistrare = NU in Config, " & _
               "sau Windows nu le-a putut salva).", vbInformation, "Robot SAP"
        Exit Sub
    End If
    zip = FaArhiva()
    If Len(zip) = 0 Then
        MsgBox "Windows n-a putut face arhiva. Capturile sunt in dosarul:" & vbCrLf & dosar & vbCrLf & vbCrLf & _
               "Il poti arhiva tu: click dreapta > Trimite la > Folder comprimat (zip).", vbExclamation, "Robot SAP"
        Capturi.ArataInExplorer dosar
        Exit Sub
    End If
    MsgBox "Arhiva e gata:" & vbCrLf & zip & vbCrLf & vbCrLf & _
           "Are capturile de ecran si foile Inregistrare si Propunere. O deschid in Explorer: " & _
           "o poti trage in conversatie.", vbInformation, "Robot SAP"
    Capturi.ArataInExplorer zip
End Sub

' Dosarul cu capturile ultimei inregistrari ("" daca nu are).
' Fisierul de intrare ales cand a pornit inregistrarea (daca mai exista).
' Din el vin valorile formularului la interpretare.
' Ce formular este fisierul de intrare (pentru mesajul de pornire).
Private Function MesajFormular() As String
    Dim cale As String, st As String

    On Error GoTo Gata
    cale = FisierIntrareAcum()
    If Len(cale) = 0 Then Exit Function
    If Not Sabloane.ExistaSabloane() Then Exit Function
    st = Sabloane.Recunoaste(cale)
    If st = SablonLogica.REC_DA Then
        MesajFormular = vbCrLf & vbCrLf & "Fisierul de intrare este formularul " & Sabloane.SablonCurent() & _
                        ": valorile din el pe care le scrii sau le lipesti in SAP se leaga singure de campurile formularului."
    ElseIf st = SablonLogica.REC_VARIANTA Then
        MesajFormular = vbCrLf & vbCrLf & "ATENTIE: fisierul de intrare seamana cu formularul " & Sabloane.SablonCurent() & _
                        ", dar difera. Invata-l intai (Panou > ""Sablon fisier""), ca valorile tastate sa fie legate de campuri."
    End If
Gata:
End Function

Public Function FisierInregistrare() As String
    Dim ws As Worksheet

    Set ws = Foi.FoaieDupaNume(FOAIE_INREG)
    If ws Is Nothing Then Exit Function
    FisierInregistrare = Trim$(CStr(ws.Range(CEL_FISIER).Value))
    If Len(FisierInregistrare) > 0 Then
        If Len(Dir(FisierInregistrare)) = 0 Then FisierInregistrare = ""
    End If
End Function

Private Function FisierIntrareAcum() As String
    On Error Resume Next
    FisierIntrareAcum = Fisier.CaleIntrare()
End Function

' Dosarul care intra in arhiva: al capturilor, sau (diferenta dupa o rulare cu poze) al rularii.
Private Function DosarDeArhivat() As String
    Dim ws As Worksheet

    DosarDeArhivat = DosarCapturi()
    If Len(DosarDeArhivat) = 0 Then Exit Function
    Set ws = Foi.FoaieDupaNume(FOAIE_INREG)
    If ws Is Nothing Then Exit Function
    If Len(Trim$(CStr(ws.Range(CEL_ARHIVA).Value))) > 0 Then
        If Len(Dir(Trim$(CStr(ws.Range(CEL_ARHIVA).Value)), vbDirectory)) > 0 Then DosarDeArhivat = Trim$(CStr(ws.Range(CEL_ARHIVA).Value))
    End If
End Function

' Contextul diferentei in foaie (N2:O7), sau gol pentru o inregistrare obisnuita.
Private Sub ScrieContextDiferenta()
    Dim etichete As Variant, valori As Variant
    Dim i As Long

    etichete = Array("Diferenta la pasul", "Sistem", "Bloc", "Fereastra", "Titlu contine", "Eroare")
    If mDiferenta Then
        valori = Array(mDifPas, mDifSistem, mDifBloc, mDifFer, mDifTitlu, mDifEroare)
    Else
        valori = Array("", "", "", "", "", "")
    End If
    On Error Resume Next
    If mUI Then
        ' SAP UI: doar sistemul (fara numar de pas: nu e o diferenta)
        mWs.Cells(RAND_DIF - 1, COL_DIF - 1).Value = "INVATA SAP UI NOU"
        mWs.Cells(RAND_DIF - 1, COL_DIF - 1).Font.Bold = True
        For i = 0 To 5
            mWs.Cells(RAND_DIF + i, COL_DIF - 1).Value = ""
            mWs.Cells(RAND_DIF + i, COL_DIF).Value = ""
        Next i
        mWs.Cells(RAND_DIF + 1, COL_DIF - 1).Value = "Sistem"
        mWs.Cells(RAND_DIF + 1, COL_DIF).Value = Setari.ProfilActivSigur()
        Exit Sub
    End If
    mWs.Cells(RAND_DIF - 1, COL_DIF - 1).Value = IIf(mDiferenta, "INVATA DIFERENTA", "")
    For i = 0 To 5
        mWs.Cells(RAND_DIF + i, COL_DIF - 1).Value = IIf(mDiferenta, etichete(i), "")
        mWs.Cells(RAND_DIF + i, COL_DIF).Value = valori(i)
    Next i
    mWs.Cells(RAND_DIF - 1, COL_DIF - 1).Font.Bold = True
End Sub

Public Function DosarCapturi() As String
    Dim ws As Worksheet

    Set ws = Foi.FoaieDupaNume(FOAIE_INREG)
    If ws Is Nothing Then Exit Function
    DosarCapturi = Trim$(CStr(ws.Range(CEL_DOSAR).Value))
    If Len(DosarCapturi) > 0 Then
        If Len(Dir(DosarCapturi, vbDirectory)) = 0 Then DosarCapturi = ""
    End If
End Function

' ---------------------------------------------------------------------
'  Fereastra din fata
' ---------------------------------------------------------------------
Private Sub CitesteFereastra(ByVal t As Double)
    Dim h As LongPtr
    Dim titlu As String, clasa As String, tip As String

    h = GetForegroundWindow()
    If h = 0 Then Exit Sub
    ' lista de istoric a SAP peste camp: nu e o fereastra noua (textul continua)
    If SapNavigare.EsteListaIstoric(h) Then
        If mTip = "SAP" Or mTip = "POPUP" Then
            If Not mListaDeschisa Then
                mListaDeschisa = True
                mNListe = mNListe + 1
            End If
            If Len(mText) > 0 Then mTextCuLista = True
            Exit Sub
        End If
    End If
    mListaDeschisa = False
    titlu = TitluFereastra(h)
    If h = mH And titlu = mTitlu Then Exit Sub

    clasa = ClasaFereastra(h)
    tip = TipFereastra(h, clasa)
    ScrieText                       ' textul tastat ramane la fereastra lui
    ScrieActivitate                 ' cat a lucrat SAP pe ecranul de dinainte
    If h <> mH Then
        mTipAnterior = mTip
        mTSchimbare = t
    End If
    mH = h
    mTitlu = titlu
    mClasa = clasa
    mTip = tip
    mBazaHwnd = 0

    Select Case tip
        Case "SAP", "POPUP", "WEB"
            mNFerestre = mNFerestre + 1
            mHkl = LayoutTastatura(h)
            mCapFerRand = Scrie(t, "FEREASTRA", tip, clasa, titlu, "", "")
            mCapFerT = t
        Case "EXCEL"
            If Not EsteRobotul(titlu) Then Scrie t, "EXCEL", "EXCEL", clasa, titlu, "", ""
        Case Else
            Scrie t, "ALTA", "ALT", clasa, "", NumeProces(h), ""
    End Select
End Sub

Private Function TipFereastra(ByVal h As LongPtr, ByVal clasa As String) As String
    Dim sap As Boolean
    Dim nume As String

    If clasa = "XLMAIN" Or clasa = "wndclass_desked_gsk" Then
        TipFereastra = "EXCEL"
        Exit Function
    End If
    nume = NumeProces(h)
    ' pagina din browser cu titlul din WebTitluContine (de ex. tichetele CSM/FSM)
    If EstePaginaWeb(h, clasa, nume) Then
        TipFereastra = "WEB"
        Exit Function
    End If
    If Len(nume) > 0 Then
        sap = (InStr(1, nume, "sap", vbTextCompare) > 0)
    Else
        sap = Potriveste(clasa, Setari.CfgOptional("SapClase", "SAP_FRONTEND_SESSION"), True)
    End If
    If Not sap Then
        TipFereastra = "ALT"
    ElseIf GetWindow(h, GW_OWNER) <> 0 Or clasa = "#32770" Then
        TipFereastra = "POPUP"                      ' fereastra detinuta de alta: dialog, popup
    Else
        TipFereastra = "SAP"
    End If
End Function

' Browser (Edge, Chrome) cu o pagina din WebTitluContine (variante despartite prin |).
Private Function EstePaginaWeb(ByVal h As LongPtr, ByVal clasa As String, ByVal proces As String) As Boolean
    Dim lista As String

    lista = Trim$(Setari.CfgOptional("WebTitluContine", ""))
    If Len(lista) = 0 Then Exit Function
    If Not (StrComp(proces, "msedge.exe", vbTextCompare) = 0 Or StrComp(proces, "chrome.exe", vbTextCompare) = 0 Or _
            (Len(proces) = 0 And Left$(clasa, 17) = "Chrome_WidgetWin_")) Then Exit Function
    EstePaginaWeb = Potriveste(TitluFereastra(h), lista, False)
End Function

' Ferestrele in care se noteaza taste, click-uri si poze.
Private Function SeNoteaza(ByVal tip As String) As Boolean
    SeNoteaza = (tip = "SAP" Or tip = "POPUP" Or tip = "WEB")
End Function

' Excelul cu robotul (aici apesi Stop): nu e export.
Private Function EsteRobotul(ByVal titlu As String) As Boolean
    Dim nume As String

    nume = ThisWorkbook.Name
    If InStrRev(nume, ".") > 1 Then nume = Left$(nume, InStrRev(nume, ".") - 1)
    EsteRobotul = (InStr(1, titlu, nume, vbTextCompare) > 0 Or InStr(1, titlu, "Robot SAP", vbTextCompare) > 0)
End Function

Private Function LayoutTastatura(ByVal h As LongPtr) As LongPtr
    Dim pid As Long, fir As Long

    fir = GetWindowThreadProcessId(h, pid)
    LayoutTastatura = GetKeyboardLayout(fir)
    If LayoutTastatura = 0 Then LayoutTastatura = GetKeyboardLayout(0)
End Function

' Numele programului ferestrei (de ex. saplogon.exe), cu cache pe proces.
Private Function NumeProces(ByVal h As LongPtr) As String
    Dim pid As Long, n As Long, ok As Long
    Dim hProc As LongPtr
    Dim buf As String

    On Error Resume Next
    GetWindowThreadProcessId h, pid
    If pid = 0 Then Exit Function
    hProc = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    If hProc = 0 Then Exit Function
    n = 520
    buf = String$(n, vbNullChar)
    ok = QueryFullProcessImageNameW(hProc, 0, StrPtr(buf), n)
    If ok <> 0 And n > 0 Then
        buf = Left$(buf, n)
        NumeProces = Mid$(buf, InStrRev(buf, "\") + 1)
    End If
    CloseHandle hProc
End Function

Private Function EsteFereastraDeLogare(ByVal titlu As String) As Boolean
    EsteFereastraDeLogare = Potriveste(titlu, "Log On|Logon|Anmeld|Password|Passwort|Kennwort|Parol", False)
End Function

' ---------------------------------------------------------------------
'  Taste si mouse
' ---------------------------------------------------------------------
Private Sub CitesteTaste(ByVal t As Double)
    Dim i As Long, vk As Long, k As Long
    Dim st As Integer
    Dim jos As Boolean, apasata As Boolean
    Dim eliberate() As Long, nEl As Long
    Dim tinute() As Long, nTi As Long

    ReDim eliberate(0 To UBound(mDeCitit) - LBound(mDeCitit) + 1)
    ReDim tinute(0 To UBound(mDeCitit) - LBound(mDeCitit) + 1)
    For i = LBound(mDeCitit) To UBound(mDeCitit)
        vk = mDeCitit(i)
        st = GetAsyncKeyState(vk)
        jos = ((st And &H8000) <> 0)
        apasata = ((st And 1) <> 0)
        If jos And Not mJos(vk) Then
            mJos(vk) = True
            mTJos(vk) = t
            tinute(nTi) = vk
            nTi = nTi + 1
        ElseIf Not jos And mJos(vk) Then
            mJos(vk) = False
            Eliberare vk, t - mTJos(vk)
        ElseIf Not jos And apasata Then
            eliberate(nEl) = vk                     ' apasata si eliberata intre doua citiri
            nEl = nEl + 1
        End If
    Next i
    ' Doua taste prinse la aceeasi citire (tastare rapida): cea deja eliberata a fost
    ' apasata inaintea celei inca tinute, deci se scrie prima. Inainte iesea in ordinea
    ' codurilor de taste (903012 devenea 093012, "of q" devenea "o fq").
    For k = 0 To nEl - 1
        Apasare eliberate(k), t
    Next k
    For k = 0 To nTi - 1
        Apasare tinute(k), t
    Next k
End Sub

Private Sub Apasare(ByVal vk As Long, ByVal t As Double)
    Dim ctrl As Boolean, alt As Boolean, shift As Boolean
    Dim ch As String
    Dim x As Long, y As Long

    CitesteFereastra t                              ' fereastra exacta in momentul tastei
    If Not SeNoteaza(mTip) Then Exit Sub

    If vk = VK_LBUTTON Or vk = VK_RBUTTON Then
        ' click-ul cu care aduci SAP (sau pagina de tichete) in fata, din Excel sau alt program, nu e un pas
        If Not SeNoteaza(mTipAnterior) And t - mTSchimbare < 0.5 Then Exit Sub
        ScrieText
        mNClick = mNClick + 1
        PunctMouse x, y
        ' captura cu un cerc rosu in locul click-ului
        CapteazaLa Scrie(t, "CLICK", mTip, mClasa, mTitlu, x & "," & y & IIf(vk = VK_RBUTTON, " (dreapta)", ""), ""), _
                   IIf(vk = VK_RBUTTON, "CLICK_DREAPTA", "CLICK"), x, y
        Exit Sub
    End If
    If EsteJos(VK_LWIN) Or EsteJos(VK_RWIN) Then Exit Sub
    ctrl = EsteJos(VK_CONTROL)
    alt = EsteJos(VK_MENU)
    shift = EsteJos(VK_SHIFT)

    If ctrl And Not alt And vk = 86 Then           ' Ctrl+V: lipire
        ScrieText
        CitesteClipboard t
        CapteazaLa Scrie(t, "LIPIRE", mTip, mClasa, mTitlu, IIf(EsteFereastraDeLogare(mTitlu), "(text ascuns)", Left$(mClip, 2000)), ""), "LIPIRE"
        Exit Sub
    End If

    If ctrl Xor alt Then                           ' scurtatura (Ctrl+Alt impreuna = AltGr, deci litera)
        ScrieText
        TastaNoua t, vk, IIf(ctrl, "CTRL+", "ALT+") & NumeInScurtatura(vk, shift)
        Exit Sub
    End If

    ch = Caracter(vk, shift, ctrl And alt)
    If Len(ch) > 0 And vk <> 9 And vk <> 13 Then   ' litera, cifra, semn, spatiu
        AdaugaLitera ch, t
        Exit Sub
    End If

    If vk = 8 And Len(mText) > 0 Then              ' Backspace cat tastezi: corectura
        mText = Left$(mText, Len(mText) - 1)
        mTextTUltim = t
        Exit Sub
    End If

    ScrieText
    TastaNoua t, vk, IIf(shift, "SHIFT+", "") & NumeTasta(vk)
End Sub

Private Sub TastaNoua(ByVal t As Double, ByVal vk As Long, ByVal nume As String)
    mNTaste = mNTaste + 1
    mRandTasta(vk) = Scrie(t, "TASTA", mTip, mClasa, mTitlu, nume, "")
    ' aceeasi tasta repetata repede (TAB TAB TAB): doar prima captura; la SAP UI fiecare (unde e cursorul)
    If mUI Or nume <> mUltimaCapTasta Or t - mUltimaCapT > 0.4 Then CapteazaLa mRandTasta(vk), "TASTA_" & nume
    mUltimaCapTasta = nume
    mUltimaCapT = t
End Sub

' Tasta tinuta apasata (Windows o repeta): noteaza cat, ca interpretorul sa estimeze.
Private Sub Eliberare(ByVal vk As Long, ByVal durata As Double)
    If durata < 0.5 Or mRandTasta(vk) = 0 Then Exit Sub
    On Error Resume Next
    mWs.Cells(mRandTasta(vk), I_DET).Value = CLng(durata * 1000)
    On Error GoTo 0
    mRandTasta(vk) = 0
End Sub

Private Function EsteJos(ByVal vk As Long) As Boolean
    EsteJos = ((GetAsyncKeyState(vk) And &H8000) <> 0)
End Function

' Caracterul produs de tasta, in layoutul ferestrei SAP ("" daca nu e caracter).
Private Function Caracter(ByVal vk As Long, ByVal shift As Boolean, ByVal altGr As Boolean) As String
    Dim stare(0 To 255) As Byte
    Dim buf As String
    Dim n As Long

    If shift Then stare(VK_SHIFT) = &H80
    If altGr Then
        stare(VK_CONTROL) = &H80
        stare(VK_MENU) = &H80
    End If
    If (GetKeyState(VK_CAPITAL) And 1) <> 0 Then stare(VK_CAPITAL) = 1
    buf = String$(8, vbNullChar)
    ' 4 = nu schimba starea tastaturii (taste moarte, accente)
    n = ToUnicodeEx(vk, MapVirtualKeyW(vk, 0), stare(0), StrPtr(buf), 8, 4, mHkl)
    If n > 0 Then
        Caracter = Left$(buf, n)
        If AscW(Left$(Caracter, 1)) < 32 Then Caracter = ""
    End If
End Function

Private Function NumeTasta(ByVal vk As Long) As String
    Select Case vk
        Case 8:   NumeTasta = "BACKSPACE"
        Case 9:   NumeTasta = "TAB"
        Case 13:  NumeTasta = "ENTER"
        Case 27:  NumeTasta = "ESC"
        Case 32:  NumeTasta = "SPACE"
        Case 33:  NumeTasta = "PGUP"
        Case 34:  NumeTasta = "PGDN"
        Case 35:  NumeTasta = "END"
        Case 36:  NumeTasta = "HOME"
        Case 37:  NumeTasta = "LEFT"
        Case 38:  NumeTasta = "UP"
        Case 39:  NumeTasta = "RIGHT"
        Case 40:  NumeTasta = "DOWN"
        Case 45:  NumeTasta = "INSERT"
        Case 46:  NumeTasta = "DELETE"
        Case 48 To 57, 65 To 90
            NumeTasta = Chr$(vk)
        Case 112 To 135
            NumeTasta = "F" & (vk - 111)
        Case Else
            NumeTasta = "#" & vk                    ' cod direct, il intelege si robotul
    End Select
End Function

' In CTRL+... si ALT+...: litera sau cifra, "/" (caseta de comanda), altfel numele tastei.
Private Function NumeInScurtatura(ByVal vk As Long, ByVal shift As Boolean) As String
    Dim ch As String

    ch = UCase$(Caracter(vk, shift, False))
    If ch = "/" Then
        NumeInScurtatura = "/"
    ElseIf Len(ch) = 1 And ((ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9")) And Not shift Then
        NumeInScurtatura = ch
    Else
        NumeInScurtatura = IIf(shift, "SHIFT+", "") & NumeTasta(vk)
    End If
End Function

' Unde e mouse-ul, fata de coltul din stanga-sus al ferestrei din fata (-1 daca nu stiu).
Private Sub PunctMouse(ByRef x As Long, ByRef y As Long)
    Dim pt As POINTAPI
    Dim r As RECTAPI

    x = -1
    y = -1
    If GetCursorPos(pt) = 0 Then Exit Sub
    If GetWindowRect(mH, r) = 0 Then Exit Sub
    x = pt.x - r.Left
    y = pt.y - r.Top
End Sub

' ---------------------------------------------------------------------
'  Textul tastat
' ---------------------------------------------------------------------
Private Sub AdaugaLitera(ByVal ch As String, ByVal t As Double)
    If Len(mText) = 0 Then
        mTextT0 = t
        mTextAscuns = EsteFereastraDeLogare(mTitlu)
    End If
    mText = mText & ch
    mTextTUltim = t
End Sub

Private Sub ScrieText()
    If Len(mText) = 0 Then Exit Sub
    ' lista de istoric deschisa chiar acum (dupa ultima litera) conteaza si ea
    If mListaDeschisa Then mTextCuLista = True
    If mTextAscuns Then
        Scrie mTextT0, "TEXT", mTip, mClasa, mTitlu, "(text ascuns: fereastra de logare)", ""
    Else
        CapteazaLa Scrie(mTextT0, "TEXT", mTip, mClasa, mTitlu, mText, IIf(mTextCuLista, DET_LISTA_ISTORIC, "")), "TEXT"
    End If
    mText = ""
    mTextCuLista = False
End Sub

' ---------------------------------------------------------------------
'  Cat lucreaza SAP: ecranul se schimba sau arata clepsidra
' ---------------------------------------------------------------------
Private Sub CitesteEcran(ByVal t As Double)
    Dim cur() As Long
    Dim w As Long, ht As Long, dif As Long
    Dim ocupat As Boolean, mouseMiscat As Boolean
    Dim pt As POINTAPI
    Dim r As RECTAPI

    If Not SeNoteaza(mTip) Then Exit Sub
    If Not SapNavigare.CopieFereastra(mH, cur, w, ht) Then Exit Sub
    ocupat = SapNavigare.ClepsidraPeFereastra(mH)

    ' mouse-ul miscat peste fereastra schimba ecranul (butoane aprinse): nu e SAP lucrand
    If GetCursorPos(pt) <> 0 Then
        If pt.x <> mMouseX Or pt.y <> mMouseY Then
            If GetWindowRect(mH, r) <> 0 Then
                mouseMiscat = (pt.x >= r.Left And pt.x < r.Right And pt.y >= r.Top And pt.y < r.Bottom)
            End If
        End If
        mMouseX = pt.x
        mMouseY = pt.y
    End If

    If mBazaHwnd = mH Then
        dif = SapNavigare.PuncteSchimbate(cur, w, ht, mBaza, mBazaW, mBazaH)
        If ocupat Or (dif >= SapNavigare.PragSchimbare() And Not mouseMiscat) Then
            If Not mInAct Then
                mInAct = True
                mActStart = t
            End If
            mActUltim = t
        ElseIf mInAct And t - mActUltim >= LINISTE_ACTIVITATE Then
            ScrieActivitate
        End If
    End If
    mBaza = cur
    mBazaW = w
    mBazaH = ht
    mBazaHwnd = mH
End Sub

Private Sub ScrieActivitate()
    If Not mInAct Then Exit Sub
    mInAct = False
    CapteazaLa Scrie(mActUltim, "ACTIVITATE", mTip, mClasa, mTitlu, "SAP a schimbat ecranul " & _
                     Format$(mActUltim - mActStart, "0.0") & " s", Round(mActStart, 3)), "SAP_GATA"
End Sub

' Captura ferestrei din fata, cu numele randului (de ex. 0042_TASTA_ENTER.jpg).
' x, y: locul click-ului, marcat cu un cerc rosu (-1 = fara marcaj).
Private Sub CapteazaLa(ByVal rand As Long, ByVal eticheta As String, _
                       Optional ByVal x As Long = -1, Optional ByVal y As Long = -1)
    Dim f As String

    If Not mCapturi Or rand <= RAND_CAP_INREG Then Exit Sub
    If Not SeNoteaza(mTip) Then Exit Sub
    f = Capturi.Salveaza(mH, Format$(rand - RAND_CAP_INREG, "0000") & "_" & eticheta, x, y)
    If Len(f) > 0 Then
        On Error Resume Next
        mWs.Cells(rand, I_CAPTURA).Value = f
        On Error GoTo 0
    End If
End Sub

' ---------------------------------------------------------------------
'  Clipboard: ce copiezi (de ex. numerele de comanda)
' ---------------------------------------------------------------------
Private Sub CitesteClipboard(ByVal t As Double)
    Dim s As Long
    Dim text As String

    s = GetClipboardSequenceNumber()
    If s = mSecventa Then Exit Sub
    On Error Resume Next
    text = Clipboard.Citeste()
    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub                                    ' ocupat acum: incerc la urmatoarea citire
    End If
    On Error GoTo 0
    mSecventa = s
    If Len(text) = 0 Then Exit Sub
    mClip = text
    If mTip = "ALT" Then
        Scrie t, "COPIERE", "ALT", "", "", "(copiat din alt program)", ""
    Else
        Scrie t, "COPIERE", mTip, mClasa, mTitlu, Left$(text, 2000), ""
    End If
End Sub

' ---------------------------------------------------------------------
'  Foaia
' ---------------------------------------------------------------------
Private Function Scrie(ByVal t As Double, ByVal tip As String, ByVal fer As String, ByVal clasa As String, _
                       ByVal titlu As String, ByVal valoare As Variant, ByVal detalii As Variant) As Long
    mNr = mNr + 1
    mRand = mRand + 1
    On Error Resume Next
    mWs.Cells(mRand, 1).Resize(1, I_NR_COL).Value = _
        Array(mNr, Round(t, 3), Now, tip, fer, clasa, titlu, valoare, detalii)
    On Error GoTo 0
    Scrie = mRand
End Function

Public Function AsiguraFoaie() As Worksheet
    Dim ws As Worksheet

    Set ws = Foi.FoaieSauNoua(FOAIE_INREG)
    If CStr(ws.Cells(RAND_CAP_INREG, I_CAPTURA).Value) <> "Captura" Then FormateazaFoaie ws
    ButoaneFoaie ws
    Set AsiguraFoaie = ws
End Function

Private Sub FormateazaFoaie(ByVal ws As Worksheet)
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 9
        .Font.Color = CUL_TEXT
    End With
    Tema.Banner ws, I_COL_FOAIE, "INREGISTRARE  -  invata sistem nou", _
        "Ce ai facut de mana in SAP: ferestre, taste, text, cat a lucrat SAP. Doar citire. " & _
        "Interpreteaza = robotul compara cu un sistem care merge si propune pasii (foaia Propunere)."
    ws.Cells(RAND_CAP_INREG, 1).Resize(1, I_COL_FOAIE).Value = _
        Array("Nr", "Timp (s)", "Ora", "Tip", "Fereastra", "Clasa", "Titlu", "Valoare", "Detalii", "Captura")
    Tema.CapTabel ws.Range(ws.Cells(RAND_CAP_INREG, 1), ws.Cells(RAND_CAP_INREG, I_COL_FOAIE))
    ws.Columns(I_NR).ColumnWidth = 6
    ws.Columns(I_T).ColumnWidth = 9
    ws.Columns(I_ORA).ColumnWidth = 9
    ws.Columns(I_TIP).ColumnWidth = 12
    ws.Columns(I_FER).ColumnWidth = 9
    ws.Columns(I_CLASA).ColumnWidth = 22
    ws.Columns(I_TITLU).ColumnWidth = 46
    ws.Columns(I_VAL).ColumnWidth = 40
    ws.Columns(I_DET).ColumnWidth = 10
    ws.Columns(I_CAPTURA).ColumnWidth = 30
    ws.Range("L1").Value = "Capturi de ecran:"
    ws.Range("L1").Font.Bold = True
    ws.Columns("L").ColumnWidth = 60
    ws.Range("M1").Value = "Fisier de intrare:"
    ws.Range("M1").Font.Bold = True
    ws.Columns("M").ColumnWidth = 60
    ws.Range(ws.Cells(RAND_CAP_INREG + 1, I_T), ws.Cells(ws.Rows.Count, I_T)).NumberFormat = "0.00"
    ws.Range(ws.Cells(RAND_CAP_INREG + 1, I_ORA), ws.Cells(ws.Rows.Count, I_ORA)).NumberFormat = "hh:mm:ss"
    ws.Range(ws.Cells(RAND_CAP_INREG + 1, I_TIP), ws.Cells(ws.Rows.Count, I_VAL)).NumberFormat = "@"
    ws.Range(ws.Cells(RAND_CAP_INREG + 1, I_DET), ws.Cells(ws.Rows.Count, I_DET)).NumberFormat = "General"
    Tema.RegulaCF ws.Range(ws.Cells(RAND_CAP_INREG + 1, 1), ws.Cells(ws.Rows.Count, I_COL_FOAIE)), _
                  "=$D7=""FEREASTRA""", CUL_FUNDAL_ALBASTRU, CUL_ALBASTRU_TEXT, True
    Tema.RegulaCF ws.Range(ws.Cells(RAND_CAP_INREG + 1, 1), ws.Cells(ws.Rows.Count, I_COL_FOAIE)), _
                  "=$D7=""CLICK""", CUL_FUNDAL_AMBRA, CUL_AMBRA_TEXT
    Tema.RegulaCF ws.Range(ws.Cells(RAND_CAP_INREG + 1, 1), ws.Cells(ws.Rows.Count, I_COL_FOAIE)), _
                  "=$D7=""ACTIVITATE""", -1, CUL_SLATE
    ws.Tab.Color = CUL_SLATE
    Tema.AspectFereastra ws, RAND_CAP_INREG, 0
    Application.ScreenUpdating = ecran
End Sub

Private Sub ButoaneFoaie(ByVal ws As Worksheet)
    Tema.ButonBara ws, "btnInregStop", Sym(9632) & "Stop inregistrare", "Inregistrare.Opreste", 0, 132, CUL_ROSU, CUL_ALB
    Tema.ButonBara ws, "btnInregInterpreteaza", Sym(9881) & "Interpreteaza", "Interpretor.InterpreteazaInregistrarea", 1, 132, CUL_ACCENT, CUL_ALB
    Tema.ButonBara ws, "btnInregPorneste", Sym(9679) & "Inregistrare noua", "Inregistrare.Porneste", 2, 132, CUL_GRI, CUL_TEXT
    Tema.ButonBara ws, "btnInregPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 3, 132, CUL_NAVY, CUL_ALB
    Tema.ButonBara ws, "btnInregArhiva", Sym(9993) & "Arhiva pentru Claude", "Inregistrare.ArhivaPentruClaude", 4, 150, CUL_VERDE, CUL_ALB
End Sub
