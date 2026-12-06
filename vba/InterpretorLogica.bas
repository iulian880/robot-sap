Attribute VB_Name = "InterpretorLogica"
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
'  InterpretorLogica - transforma o inregistrare (fluxul facut de mana in
'  SAP) in pasi pentru robot, comparand-o cu pasii unui sistem care merge
'  deja (modelul, de obicei S4). Propune si setarile sistemului nou.
'
'  Doar logica: nu citeste foi si nu apeleaza Windows. Foile, butoanele
'  si dialogurile sunt in modulul Interpretor; inregistrarea in Inregistrare.
'
'  Ce deduce singur:
'   - pasii: taste de navigare (TAB*3 ENTER), texte, ferestre si popup-uri,
'     titlurile (fara "SID(sesiune)/client"), drumul inapoi cu F3;
'   - textele: tranzactia din caseta de comanda, calea fisierului
'     ({CALE_FISIER}), data de azi ({AZI}), numele exporturilor si
'     numerele de comanda, dupa model;
'   - asteptarile: unde SAP lucreaza fara sa schimbe fereastra pune
'     ASTEAPTA_SCHIMBARE, cu valori dupa cat a lucrat SAP in inregistrare;
'   - timpii de asteptare (Timeout) mai mari unde sistemul e mai lent;
'   - ce are modelul si nu se vede in inregistrare (export, clipboard,
'     pasii care creeaza documente) si ce e nou fata de model;
'   - setarile: SID-ul (SapTitluContine), clasele ferestrelor, timeout-urile.
'  Tot ce nu e sigur primeste "VERIFICA" si o explicatie.
' =====================================================================

' Evenimentele inregistrate (tabloul E, randuri 1..n)
Public Const EV_T As Long = 1          ' secunde de la pornirea inregistrarii
Public Const EV_TIP As Long = 2        ' FEREASTRA TASTA TEXT LIPIRE COPIERE CLICK ACTIVITATE EXCEL ALTA STOP
Public Const EV_FER As Long = 3        ' SAP sau POPUP (la FEREASTRA)
Public Const EV_CLASA As Long = 4
Public Const EV_TITLU As Long = 5
Public Const EV_VAL As Long = 6        ' TASTA: tasta; TEXT/LIPIRE/COPIERE: textul; CLICK: "x,y"
Public Const EV_DET As Long = 7        ' TASTA: cat a fost tinuta (ms); ACTIVITATE: secunda la care a inceput
Public Const EV_CAPTURA As Long = 8    ' captura de ecran facuta la eveniment (numele fisierului)
Public Const EV_NR_COL As Long = 8

' Pasii (modelul si propunerea). Primele 10 coloane sunt cele din foaia de pasi.
Public Const ST_NR As Long = 1
Public Const ST_ACTIV As Long = 2
Public Const ST_BLOC As Long = 3
Public Const ST_FER As Long = 4
Public Const ST_TITLU As Long = 5
Public Const ST_ACT As Long = 6
Public Const ST_VAL As Long = 7
Public Const ST_CREEAZA As Long = 8
Public Const ST_TIMEOUT As Long = 9
Public Const ST_OBS As Long = 10
Public Const ST_SURSA As Long = 11       ' de unde vine pasul (model, inregistrare, amandoua)
Public Const ST_VERIF As Long = 12       ' "VERIFICA" cand interpretorul nu e sigur
Public Const ST_VAZUT As Long = 13       ' titlul complet vazut in inregistrare
Public Const ST_DURATA As Long = 14      ' cat a lucrat SAP dupa pas, in inregistrare (s)
Public Const ST_MOD As Long = 15         ' tastat / lipit / click / estimat
Public Const ST_CLASA As Long = 16       ' la TEXT: TRANZ CALE DATA FISIER NUMERE ALT
Public Const ST_DUPA_FER As Long = 17    ' fereastra aparuta dupa pas: SAP / POPUP
Public Const ST_DUPA_TITLU As Long = 18  ' si titlul ei
Public Const ST_INTARZIERE As Long = 19  ' dupa cate secunde a aparut fereastra pasului
Public Const ST_CAPTURA As Long = 20     ' captura de ecran de la inceputul pasului
Public Const ST_LISTA As Long = 21       ' la TEXT: "DA" = lista de istoric a SAP era deschisa
Public Const ST_ORIG As Long = 22        ' la TEXT: textul tastat (inainte sa devina {F:camp})
Public Const ST_NR_COL As Long = 22

Public Const VERIFICA As String = "VERIFICA"

Private Const GOL As Double = -2#           ' costul unui pas fara pereche, la aliniere
Private Const PRAG_PERECHE As Double = 1#   ' sub atat, doi pasi nu sunt considerati acelasi
Private Const DURATA_ASTEPTARE As Double = 0.6  ' s: de aici in sus SAP "lucreaza" dupa o tasta
Private Const PAUZA_LANT As Double = 3#         ' s: schimbari de ecran la cel mult atat una de alta = acelasi lucru
Private Const DUBLU_CLICK As Double = 0.6        ' s: doua click-uri in acelasi loc = dublu-click
Private Const DET_LISTA As String = "lista de istoric"   ' EV_DET la TEXT (vezi Inregistrare)
Private Const OCOL_TASTE As Long = 20           ' atatea taste de navigare la rand = ocol
' v4.09 (PT, Approval Framework): ecranele VF01 de dupa salvarea comenzii (ALT+S B). Comanda blocata = VF01 ramane
' pe ecranul de start, cu "No billing documents were generated" (AFC0008280, 02.12.2026).
Public Const ECRAN_VF01_BLOCAT As String = "Create Billing Document"
Public Const ECRAN_VF01_FACTURARE As String = "Overview of Billing Items"
Public Const DUPA_APPROVAL_BLOCAT As String = "BLOCAT"
Public Const DUPA_APPROVAL_FACTURARE As String = "FACTURARE"
Private Const OCOL_CTRL_TAB As Long = 8         ' sau atatea CTRL+TAB (un ecran SAP are de obicei 5-7 blocuri)

' Pasii deduse din inregistrare (transpusi: coloana, rand)
Private mR() As Variant
Private mNR As Long
' Propunerea (transpusa)
Private mP() As Variant
Private mNP As Long
' Data inregistrarii (pentru {AZI})
Private mData As Date
' Pasii inregistrati deja potriviti cu un pas fara taste din model
Private mFolosit() As Boolean
' Formularul de intrare (modulul Sabloane): (i, 1..4) = nume, valoare, text afisat, descriere.
' Textele tastate egale cu o valoare din formular devin {F:nume}.
Private mCampuri As Variant
Private mNrCampuri As Long
' Fisierul de intrare (fara extensie): fereastra lui de Excel nu e un export
Private mFisierIntrare As String
' Fara model: pasii vin doar din inregistrare (de ex. VA01 / VF01 pentru un formular)
Private mFaraModel As Boolean
' Modelul ales a fost lasat deoparte (alte tranzactii decat inregistrarea): de ce
Private mModelIgnorat As String
' De cate ori a aparut lista de istoric a SAP ca fereastra separata (inregistrari vechi)
Private mListeIstoric As Long

' ---------------------------------------------------------------------
'  Intrarea principala.
'   E, nE        evenimentele (EV_*)
'   M, nModel        pasii modelului (primele 10 coloane ST_*), toti, si inactivi
'   dataInreg    ziua inregistrarii
'   acum         valorile curente din Config: (1) SapClase (2) PopupClase
'                (3) TimeoutSec (4) TimeoutExportSec
'   P, nP        propunerea (randuri x ST_NR_COL)
'   cfg, nCfg    setarile propuse (randuri x 3: cheie, valoare, de ce)
'   rezumat      cateva randuri pentru capul foii de propunere
' ---------------------------------------------------------------------
Public Sub Interpreteaza(ByRef E As Variant, ByVal nE As Long, ByRef Model As Variant, ByVal nModel As Long, _
                         ByVal dataInreg As Date, ByRef acum As Variant, _
                         ByRef P As Variant, ByRef nP As Long, _
                         ByRef cfg As Variant, ByRef nCfg As Long, ByRef rezumat As String)
    Dim i As Long, c As Long
    Dim nVerif As Long, nNoi As Long, nInactivi As Long, nAmbele As Long
    Dim rez() As Variant, cfgLocal() As Variant
    Dim Ec() As Variant, nEc As Long

    mData = dataInreg
    mModelIgnorat = ""
    mListeIstoric = 0
    CurataListaIstoric E, nE, Ec, nEc
    ConstruiestePasi Ec, nEc
    ' alt flux decat modelul (de ex. VA01 + VF01 fata de /RB4R + VF04 + V.21): fara model
    If nModel > 0 Then
        mModelIgnorat = ModelNepotrivit(Model, nModel)
        If Len(mModelIgnorat) > 0 Then nModel = 0
    End If
    mFaraModel = (nModel = 0)
    Combina Model, nModel, CDbl(acum(3))
    If mFaraModel Then DupaInregistrare
    MarcheazaOcoluri

    ReDim rez(1 To IIf(mNP > 0, mNP, 1), 1 To ST_NR_COL)
    For i = 1 To mNP
        mP(ST_NR, i) = i
        For c = 1 To ST_NR_COL
            rez(i, c) = mP(c, i)
        Next c
        If mP(ST_VERIF, i) = VERIFICA Then nVerif = nVerif + 1
        If mP(ST_SURSA, i) = "inregistrare" Then nNoi = nNoi + 1
        If mP(ST_SURSA, i) = "amandoua" Then nAmbele = nAmbele + 1
        If UCase$(CStr(mP(ST_ACTIV, i))) = "NU" Then nInactivi = nInactivi + 1
    Next i
    nP = mNP
    P = rez

    PropuneConfig Ec, nEc, acum, cfgLocal, nCfg
    cfg = cfgLocal

    If mFaraModel Then
        rezumat = mNP & " pasi din inregistrare (fara model); " & NumarDinFormular() & " valori din formular; " & _
                  nInactivi & " dezactivati; " & nVerif & " de verificat."
        If Len(mModelIgnorat) > 0 Then rezumat = "Fara model: " & mModelIgnorat & ". " & rezumat
    Else
        rezumat = mNP & " pasi: " & nAmbele & " recunoscuti din model, " & nNoi & " noi, " & _
                  nInactivi & " dezactivati (nu apar in inregistrare); " & nVerif & " de verificat." & _
                  IIf(NumarDinFormular() > 0, " " & NumarDinFormular() & " valori din formular.", "")
    End If
    If mListeIstoric > 0 Then
        rezumat = rezumat & " Lista de istoric a SAP a aparut de " & mListeIstoric & _
                  " ori: textele rupte de ea le-am lipit la loc (o opresti din SAP GUI: Options > Local Data > History)."
    End If
End Sub

' ---------------------------------------------------------------------
'  "Invata diferenta": pasii interpretati din bucata facuta de mana (dupa ce
'  robotul s-a oprit la pasul N) devin pasi de adaugat inainte de pasul N.
'   P, nP             propunerea (randuri x ST_NR_COL), schimbata aici
'   ferPas, titluPas  fereastra pe care o astepta pasul N
'   bloc              blocul pasului N: pasii noi intra in el
'  Bucata incepe pe un popup pe care pasul N nu il astepta (o fereastra noua,
'  de ex. un avertisment doar la unii clienti): primul pas pe el devine
'  TASTE_DACA_APARE (cu tastele lui, sau fara taste daca incepe cu un text),
'  iar pasii urmatori de pe acelasi popup ruleaza doar daca el apare (Flux).
'  Pasii de dupa popup (sau toti, daca nu e popup nou) ar rula mereu: VERIFICA.
'  Intoarce o propozitie pentru rezumat.
' ---------------------------------------------------------------------
Public Function PasiDiferenta(ByRef P As Variant, ByRef nP As Long, ByVal ferPas As String, _
                              ByVal titluPas As String, ByVal bloc As String) As String
    Dim rez() As Variant
    Dim i As Long, c As Long, k As Long, n As Long, prim As Long
    Dim titluPopup As String
    Dim popupNou As Boolean, marcaj As Boolean, pePopup As Boolean

    If nP = 0 Then
        PasiDiferenta = "In bucata facuta de mana nu e nicio tasta sau text in SAP (doar click-uri?): trimite arhiva si primesti pasii cu taste."
        Exit Function
    End If
    For prim = 1 To nP
        If UCase$(CStr(P(prim, ST_ACTIV))) <> "NU" Then Exit For
    Next prim
    If prim <= nP Then
        If UCase$(CStr(P(prim, ST_FER))) = "POPUP" Then
            titluPopup = CStr(P(prim, ST_TITLU))
            popupNou = Not (UCase$(Trim$(ferPas)) = "POPUP" And TitluContine(titluPopup, titluPas))
        End If
    End If
    ' fara taste pe primul pas al popup-ului (de ex. un text): un pas separat care doar il asteapta
    marcaj = popupNou
    If popupNou Then marcaj = (UCase$(CStr(P(prim, ST_ACT))) <> "TASTE")
    n = nP + IIf(marcaj, 1, 0)
    ReDim rez(1 To n, 1 To ST_NR_COL)
    k = 0
    pePopup = popupNou
    For i = 1 To nP
        If marcaj And i = prim Then
            k = k + 1
            rez(k, ST_ACTIV) = "DA"
            rez(k, ST_FER) = "POPUP"
            rez(k, ST_TITLU) = titluPopup
            rez(k, ST_ACT) = "TASTE_DACA_APARE"
            rez(k, ST_VAL) = ""
            rez(k, ST_SURSA) = "diferenta"
            rez(k, ST_OBS) = "Fereastra noua (invatata la diferenta): o astept cel mult TimeoutPopupOptionalSec; " & _
                             "pasii de pe ea ruleaza doar daca apare."
        End If
        k = k + 1
        For c = 1 To ST_NR_COL
            rez(k, c) = P(i, c)
        Next c
        rez(k, ST_SURSA) = "diferenta"
        If pePopup And i >= prim Then
            If Not (UCase$(CStr(P(i, ST_FER))) = "POPUP" And StrComp(CStr(P(i, ST_TITLU)), titluPopup, vbTextCompare) = 0) Then pePopup = False
        End If
        If popupNou And Not marcaj And i = prim Then
            rez(k, ST_ACT) = "TASTE_DACA_APARE"
            rez(k, ST_OBS) = Trim$("Fereastra noua (invatata la diferenta): tastele se apasa doar daca apare. " & CStr(P(i, ST_OBS)))
        ElseIf Not pePopup And i >= prim Then
            rez(k, ST_VERIF) = VERIFICA
            rez(k, ST_OBS) = Trim$("Ruleaza mereu, nu doar cand apare o fereastra noua: verifica daca trebuie la toate rularile. " & CStr(P(i, ST_OBS)))
        End If
    Next i
    For k = 1 To n
        rez(k, ST_NR) = k
        rez(k, ST_BLOC) = bloc
    Next k
    P = rez
    nP = n
    If popupNou Then
        PasiDiferenta = "Fereastra noua '" & titluPopup & "': pasii de pe ea ruleaza doar cand apare."
    Else
        PasiDiferenta = "Nu e o fereastra noua (diferenta e pe ecranul asteptat de pas): pasii noi ar rula mereu, verifica-i."
    End If
End Function

' Titlul ferestrei contine textul cautat (ca "Titlu contine" din pasi)?
Private Function TitluContine(ByVal titlu As String, ByVal cautat As String) As Boolean
    If Len(Trim$(cautat)) = 0 Then
        TitluContine = True
    Else
        TitluContine = (InStr(1, titlu, Trim$(cautat), vbTextCompare) > 0)
    End If
End Function

' Modelul ales nu se potrivea (alte tranzactii): de ce. "" = modelul a fost folosit.
Public Function ModelIgnorat() As String
    ModelIgnorat = mModelIgnorat
End Function

' Formularul de intrare, inainte de Interpreteaza (nC = 0: fara formular).
Public Sub SeteazaCampuri(ByRef C As Variant, ByVal nC As Long, ByVal fisierIntrare As String)
    mNrCampuri = nC
    If nC > 0 Then
        mCampuri = C
    Else
        mCampuri = Empty
    End If
    mFisierIntrare = fisierIntrare
End Sub

Private Function NumarDinFormular() As Long
    Dim i As Long

    For i = 1 To mNP
        If CStr(mP(ST_CLASA, i)) = "CAMP" And CStr(mP(ST_ACT, i)) = "TEXT" Then NumarDinFormular = NumarDinFormular + 1
    Next i
End Function

' =====================================================================
'  1. Din evenimente, pasii vazuti in inregistrare
' =====================================================================
Private Sub ConstruiestePasi(ByRef E As Variant, ByVal nE As Long)
    Dim i As Long, k As Long, n As Long
    Dim tip As String, tasta As String
    Dim curFer As String, curTitlu As String
    Dim pendTaste As String, pendFer As String, pendTitlu As String, pendMod As String, pendCaptura As String
    Dim pendT As Double, pendIntarziere As Double
    Dim ultimPas As Long
    Dim tUltimaTasta As Double, intarziereFereastra As Double
    Dim ultimClip As String, text As String
    Dim t As Double, t0 As Double, dur As Double, tLant As Double
    Dim pasClick As Long, clickXY As String, clickT As Double, xy As String
    Dim combinat As Boolean

    ReDim mR(1 To ST_NR_COL, 1 To 32)
    mNR = 0
    intarziereFereastra = -1

    For i = 1 To nE
        tip = UCase$(Trim$(CStr(E(i, EV_TIP))))
        t = Num(E(i, EV_T))
        Select Case tip
            Case "FEREASTRA"
                GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                ' fereastra noua dupa ultimul pas: o tin minte pentru asteptari si timeout
                If ultimPas > 0 Then
                    If Len(CStr(mR(ST_DUPA_FER, ultimPas))) = 0 Then
                        mR(ST_DUPA_FER, ultimPas) = CStr(E(i, EV_FER))
                        mR(ST_DUPA_TITLU, ultimPas) = CStr(E(i, EV_TITLU))
                    End If
                End If
                If tUltimaTasta > 0 Then intarziereFereastra = Zecimi(t - tUltimaTasta)
                curFer = UCase$(CStr(E(i, EV_FER)))
                curTitlu = CStr(E(i, EV_TITLU))

            Case "EXCEL", "ALTA"
                GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                If tip = "EXCEL" Then
                    text = FisierDinTitluExcel(CStr(E(i, EV_TITLU)))
                    ' formularul de intrare (din el s-au copiat valori), nu un export
                    If Len(mFisierIntrare) > 0 And StrComp(text, mFisierIntrare, vbTextCompare) = 0 Then text = ""
                    If Len(text) > 0 Then
                        n = PasNou(mR, mNR)
                        mR(ST_FER, n) = "-"
                        mR(ST_ACT, n) = "EXPORT"
                        mR(ST_VAL, n) = text
                        mR(ST_VAZUT, n) = CStr(E(i, EV_TITLU))
                        If tUltimaTasta > 0 Then mR(ST_INTARZIERE, n) = Zecimi(t - tUltimaTasta)
                        mR(ST_SURSA, n) = "inregistrare"
                        ultimPas = n
                    End If
                End If
                curFer = ""

            Case "TASTA"
                If Len(curFer) > 0 Then
                    tasta = UCase$(Trim$(CStr(E(i, EV_VAL))))
                    If Len(pendTaste) > 0 And (pendFer <> curFer Or pendTitlu <> curTitlu) Then
                        GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                    End If
                    If Len(pendTaste) = 0 Then
                        pendFer = curFer
                        pendTitlu = curTitlu
                        pendT = t
                        pendMod = "tastat"
                        pendIntarziere = intarziereFereastra
                        pendCaptura = CStr(E(i, EV_CAPTURA))
                        intarziereFereastra = -1
                    End If
                    ' tasta tinuta apasata: Windows o repeta (dupa 0,5 s, cam 30 pe secunda)
                    k = RepetariEstimate(Num(E(i, EV_DET)), tasta)
                    If k > 1 Then pendMod = "estimat"
                    Do While k > 0
                        pendTaste = Trim$(pendTaste & " " & tasta)
                        k = k - 1
                    Loop
                    tUltimaTasta = t
                    tLant = t
                End If

            Case "TEXT", "LIPIRE"
                ' doar spatii tastate (de ex. o bifa): e tasta SPACE, nu text
                If tip = "TEXT" And Len(CStr(E(i, EV_VAL))) > 0 And Len(Trim$(CStr(E(i, EV_VAL)))) = 0 And Len(curFer) > 0 Then
                    If Len(pendTaste) > 0 And (pendFer <> curFer Or pendTitlu <> curTitlu) Then
                        GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                    End If
                    If Len(pendTaste) = 0 Then
                        pendFer = curFer
                        pendTitlu = curTitlu
                        pendT = t
                        pendMod = "tastat"
                        pendIntarziere = intarziereFereastra
                        pendCaptura = CStr(E(i, EV_CAPTURA))
                        intarziereFereastra = -1
                    End If
                    For k = 1 To Len(CStr(E(i, EV_VAL)))
                        pendTaste = Trim$(pendTaste & " SPACE")
                    Next k
                    tUltimaTasta = t
                    tLant = t
                Else
                    GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                    text = CStr(E(i, EV_VAL))
                    If tip = "LIPIRE" And Len(text) = 0 Then text = ultimClip
                    ' text tastat imediat dupa alt text, fara nicio tasta intre ele, cand primul nu e
                    ' un cod care umple campul: e acelasi camp (inregistrarea rupe textul la pauze)
                    n = 0
                    If tip = "TEXT" And Len(curFer) > 0 And ultimPas > 0 And ultimPas = mNR Then
                        If CStr(mR(ST_ACT, ultimPas)) = "TEXT" And CStr(mR(ST_MOD, ultimPas)) = "tastat" And _
                           CStr(mR(ST_FER, ultimPas)) = curFer And CStr(mR(ST_TITLU, ultimPas)) = curTitlu Then
                            If Not PoateUmpleCampul(CStr(mR(ST_VAL, ultimPas))) Then n = ultimPas
                        End If
                    End If
                    If n > 0 Then
                        mR(ST_VAL, n) = CStr(mR(ST_VAL, n)) & text
                        mR(ST_ORIG, n) = mR(ST_VAL, n)
                        If InStr(1, CStr(E(i, EV_DET)), DET_LISTA, vbTextCompare) > 0 Then mR(ST_LISTA, n) = "DA"
                        tUltimaTasta = t
                        tLant = t
                    ElseIf Len(curFer) > 0 Then
                        n = PasNou(mR, mNR)
                        mR(ST_FER, n) = curFer
                        mR(ST_TITLU, n) = curTitlu
                        mR(ST_VAZUT, n) = curTitlu
                        mR(ST_ACT, n) = "TEXT"
                        mR(ST_VAL, n) = text
                        mR(ST_MOD, n) = IIf(tip = "LIPIRE", "lipit", "tastat")
                        mR(ST_ORIG, n) = text
                        If InStr(1, CStr(E(i, EV_DET)), DET_LISTA, vbTextCompare) > 0 Then mR(ST_LISTA, n) = "DA"
                        mR(ST_INTARZIERE, n) = intarziereFereastra
                        mR(ST_CAPTURA, n) = CStr(E(i, EV_CAPTURA))
                        mR(ST_SURSA, n) = "inregistrare"
                        intarziereFereastra = -1
                        ultimPas = n
                        tUltimaTasta = t
                        tLant = t
                    End If
                End If

            Case "COPIERE"
                ultimClip = CStr(E(i, EV_VAL))
                ' Ctrl+C pe numarul unui document (de ex. factura propusa de SAP in VF02):
                ' robotul il citeste singur si il scrie in Rezultate (actiunea CITESTE)
                If Len(curFer) > 0 And Len(pendTaste) > 0 And pendFer = curFer And pendTitlu = curTitlu Then
                    text = NumarDocument(ultimClip)
                    If UltimaTasta(pendTaste) = "CTRL+C" And Len(text) > 0 Then
                        pendTaste = Trim$(Left$(pendTaste, Len(pendTaste) - Len("CTRL+C")))
                        GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                        pendTaste = ""
                        n = PasNou(mR, mNR)
                        mR(ST_FER, n) = curFer
                        mR(ST_TITLU, n) = curTitlu
                        mR(ST_VAZUT, n) = curTitlu
                        mR(ST_ACT, n) = "CITESTE"
                        mR(ST_VAL, n) = IIf(Left$(BlocDinTitlu(curTitlu), 2) = "VF", "FACTURA", "COMANDA")
                        mR(ST_MOD, n) = "tastat"
                        mR(ST_SURSA, n) = "inregistrare"
                        mR(ST_OBS, n) = "ai copiat numarul " & text & " (Ctrl+C): robotul il citeste singur si il scrie in Rezultate"
                        ultimPas = n
                    End If
                End If

            Case "CLICK"
                GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                xy = CStr(E(i, EV_VAL))
                ' click in afara ferestrei SAP (coordonate negative: de ex. pe butonul Stop din Excel)
                If Len(curFer) > 0 And Not ClickInAfara(xy) Then
                    combinat = False
                    If pasClick > 0 And pasClick = ultimPas Then
                        If CStr(mR(ST_TITLU, pasClick)) = curTitlu And CStr(mR(ST_MOD, pasClick)) = "click" Then
                            If xy = clickXY And t - clickT <= DUBLU_CLICK Then
                                ' dublu-click: in SAP acelasi lucru face F2 (alege / deschide)
                                mR(ST_VAL, pasClick) = "F2"
                                mR(ST_MOD, pasClick) = "dublu-click"
                                mR(ST_OBS, pasClick) = "dublu-click cu mouse-ul la " & xy & ": robotul apasa F2 (in SAP F2 = dublu-click)"
                                combinat = True
                            ElseIf ClickInMeniu(clickXY) And t - clickT <= 8 Then
                                ' click pe meniu, apoi pe o comanda din el: un singur pas
                                mR(ST_MOD, pasClick) = "meniu"
                                mR(ST_OBS, pasClick) = "comanda din meniu, cu mouse-ul (meniul la " & clickXY & ", comanda la " & xy & _
                                                       "): robotul nu da click; scrie ALT + litera subliniata a meniului, " & _
                                                       "apoi litera subliniata a comenzii (de ex. ALT+S B)"
                                combinat = True
                            End If
                        End If
                    End If
                    If Not combinat Then
                        n = PasNou(mR, mNR)
                        mR(ST_FER, n) = curFer
                        mR(ST_TITLU, n) = curTitlu
                        mR(ST_VAZUT, n) = curTitlu
                        mR(ST_ACT, n) = "TASTE"
                        mR(ST_VAL, n) = ""
                        mR(ST_MOD, n) = "click"
                        mR(ST_INTARZIERE, n) = intarziereFereastra
                        mR(ST_OBS, n) = "click cu mouse-ul la " & xy
                        mR(ST_CAPTURA, n) = CStr(E(i, EV_CAPTURA))
                        mR(ST_SURSA, n) = "inregistrare"
                        intarziereFereastra = -1
                        ultimPas = n
                        pasClick = n
                    End If
                    clickXY = xy
                    clickT = t
                    tUltimaTasta = t
                    tLant = t
                End If

            Case "ACTIVITATE"
                ' SAP a schimbat ecranul intre t0 si t. Conteaza doar daca vine in lant dupa
                ' tasta (pauze de cel mult PAUZA_LANT). Inregistrarea nu noteaza schimbarile
                ' facute de mouse (hover), deci o pauza lunga inseamna ca SAP terminase.
                GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
                t0 = Num(E(i, EV_DET))
                If ultimPas > 0 And tUltimaTasta > 0 And t0 >= tUltimaTasta - 0.1 And t0 - tLant <= PAUZA_LANT Then
                    dur = Zecimi(t - tUltimaTasta)
                    If dur > Num(mR(ST_DURATA, ultimPas)) Then mR(ST_DURATA, ultimPas) = dur
                    tLant = t
                End If

            Case "STOP"
                GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura
        End Select
    Next i
    GolesteTaste pendTaste, pendFer, pendTitlu, pendMod, pendT, pendIntarziere, ultimPas, pendCaptura

    ClasificaTexte
    AdaugaComanda
    PuneUrmatorul
    StrangeF3
    AdaugaAsteptari
End Sub

' Tastele adunate in aceeasi fereastra devin un pas TASTE ("TAB*3 ENTER").
Private Sub GolesteTaste(ByRef taste As String, ByVal fer As String, ByVal titlu As String, ByVal modTaste As String, _
                         ByVal t As Double, ByVal intarziere As Double, ByRef ultimPas As Long, _
                         Optional ByVal captura As String = "")
    Dim n As Long

    If Len(taste) = 0 Then Exit Sub
    n = PasNou(mR, mNR)
    mR(ST_FER, n) = fer
    mR(ST_TITLU, n) = titlu
    mR(ST_VAZUT, n) = titlu
    mR(ST_ACT, n) = "TASTE"
    mR(ST_VAL, n) = Comprima(taste)
    mR(ST_MOD, n) = modTaste
    mR(ST_INTARZIERE, n) = intarziere
    mR(ST_SURSA, n) = "inregistrare"
    mR(ST_CAPTURA, n) = captura
    If modTaste = "estimat" Then
        mR(ST_VERIF, n) = VERIFICA
        mR(ST_OBS, n) = "o tasta a fost tinuta apasata: numarul de repetari e estimat"
    End If
    ultimPas = n
    taste = ""
End Sub

Private Function RepetariEstimate(ByVal msTinuta As Double, ByVal tasta As String) As Long
    RepetariEstimate = 1
    If msTinuta <= 500 Then Exit Function
    ' doar tastele care se repeta firesc (sageti, TAB, pagini)
    Select Case tasta
        Case "UP", "DOWN", "LEFT", "RIGHT", "TAB", "SHIFT+TAB", "PGUP", "PGDN", "BACKSPACE", "DELETE"
            RepetariEstimate = 1 + Int((msTinuta - 500) / 33)
    End Select
End Function

' La fiecare TEXT: ce fel de text e (tranzactie, cale, data, ...) si, daca e
' o valoare din formularul de intrare, de unde vine ({F:camp}).
Private Sub ClasificaTexte()
    Dim i As Long
    Dim dupaComanda As Boolean, dupaClick As Boolean

    For i = 1 To mNR
        If mR(ST_ACT, i) = "TEXT" Then
            dupaComanda = False
            dupaClick = False
            If i > 1 Then
                If mR(ST_ACT, i - 1) = "TASTE" Then
                    dupaComanda = (UltimaTasta(CStr(mR(ST_VAL, i - 1))) = "CTRL+/")
                    dupaClick = (CStr(mR(ST_MOD, i - 1)) = "click" And CStr(mR(ST_TITLU, i - 1)) = CStr(mR(ST_TITLU, i)))
                End If
            End If
            mR(ST_CLASA, i) = ClasaText(CStr(mR(ST_VAL, i)), dupaComanda, CStr(mR(ST_FER, i)), CStr(mR(ST_TITLU, i)))
            ' cod de tranzactie tastat direct in SAP Easy Access (cursorul era in caseta de comanda)
            If CStr(mR(ST_CLASA, i)) <> "TRANZ" Then
                If EsteTranzactieTastata(CStr(mR(ST_VAL, i)), CStr(mR(ST_FER, i)), CStr(mR(ST_TITLU, i))) Then
                    mR(ST_CLASA, i) = "TRANZ"
                    mR(ST_VAL, i) = "/n" & UCase$(Trim$(CStr(mR(ST_VAL, i))))
                    mR(ST_OBS, i) = "tranzactie tastata direct in SAP Easy Access: robotul deschide intai caseta de comanda " & _
                                    "(CTRL+/) si scrie /n inainte, ca sa mearga din orice ecran"
                End If
            End If
            ' click in caseta de comanda, apoi /nTRANZACTIE: robotul foloseste CTRL+/
            If dupaClick And UCase$(CStr(mR(ST_FER, i))) = "SAP" Then
                If mR(ST_CLASA, i) = "TRANZ" Then
                    mR(ST_VAL, i - 1) = "CTRL+/"
                    mR(ST_MOD, i - 1) = "tastat"
                    mR(ST_OBS, i - 1) = "click in caseta de comanda: robotul apasa CTRL+/"
                End If
            End If
            If mNrCampuri > 0 Then
                Select Case CStr(mR(ST_CLASA, i))
                    Case "ALT", "NUMERE", "DATA"
                        LeagaDeFormular i
                End Select
            End If
        End If
    Next i
End Sub

' Textul tastat este o valoare din formular? Atunci pasul scrie {F:camp}, nu textul fix.
' Mai multe campuri cu aceeasi valoare: aleg primul (nu coloana de numerotare), cu VERIFICA.
Private Sub LeagaDeFormular(ByVal i As Long)
    Dim k As Long, p As Long, bestP As Long, best As Long, q As Long
    Dim forma As String, formaBest As String, alte As String, tastat As String, note As String
    Dim inversat As String, corectat As String

    tastat = CStr(mR(ST_VAL, i))
    For k = 1 To mNrCampuri
        p = SablonLogica.PotrivesteCamp(tastat, mCampuri(k, 2), CStr(mCampuri(k, 3)), forma)
        If p > 0 Then
            If best = 0 Then
                best = k
                bestP = p
                formaBest = forma
            ElseIf p < bestP Then
                alte = ""                           ' cele de dinainte se potriveau mai slab
                best = k
                bestP = p
                formaBest = forma
            ElseIf p = bestP Then
                If EsteColoanaNumarare(CStr(mCampuri(best, 1))) And Not EsteColoanaNumarare(CStr(mCampuri(k, 1))) Then
                    alte = alte & IIf(Len(alte) > 0, ", ", "") & CStr(mCampuri(best, 1))
                    best = k
                    formaBest = forma
                Else
                    alte = alte & IIf(Len(alte) > 0, ", ", "") & CStr(mCampuri(k, 1))
                End If
            End If
        End If
    Next k
    ' Inregistrarea poate inversa doua litere tastate foarte repede (093012 in loc de 903012):
    ' daca nu se potriveste exact, incerc si cu doua litere vecine schimbate intre ele.
    If best = 0 And Len(tastat) >= 3 And Len(tastat) <= 60 Then
        For q = 1 To Len(tastat) - 1
            If Mid$(tastat, q, 1) <> Mid$(tastat, q + 1, 1) Then
                inversat = Left$(tastat, q - 1) & Mid$(tastat, q + 1, 1) & Mid$(tastat, q, 1) & Mid$(tastat, q + 2)
                For k = 1 To mNrCampuri
                    p = SablonLogica.PotrivesteCamp(inversat, mCampuri(k, 2), CStr(mCampuri(k, 3)), forma)
                    If p > 0 And (best = 0 Or p < bestP) Then
                        best = k
                        bestP = p
                        formaBest = forma
                        corectat = inversat
                    End If
                Next k
            End If
        Next q
    End If
    If best = 0 Then Exit Sub

    mR(ST_CLASA, i) = "CAMP"
    mR(ST_VAL, i) = SablonLogica.Substituent(CStr(mCampuri(best, 1)), formaBest)
    note = "din formular: " & CStr(mCampuri(best, 4)) & " = '" & Trim$(ScurtText(IIf(Len(corectat) > 0, corectat, tastat))) & "'"
    If Len(corectat) > 0 Then
        mR(ST_VERIF, i) = VERIFICA
        note = note & "; in inregistrare apare '" & ScurtText(tastat) & "': doua litere inversate la citire (tastare rapida), " & _
                      "verifica pe captura ce era pe ecran"
    End If
    If Left$(formaBest, 7) = "STANGA:" Then note = note & " (doar inceputul: campul din SAP e mai scurt)"
    If Len(alte) > 0 Then
        mR(ST_VERIF, i) = VERIFICA
        note = note & "; aceeasi valoare au si: " & alte & " - pune numele potrivit daca nu e acesta"
    End If
    If Len(Trim$(tastat)) <= 2 Then
        mR(ST_VERIF, i) = VERIFICA
        note = note & "; text scurt: verifica daca vine mereu din formular sau e un text fix"
    End If
    If EsteDataAzi(tastat) Then
        mR(ST_VERIF, i) = VERIFICA
        note = note & "; e si data de azi: daca vrei mereu data zilei, scrie {AZI}"
    End If
    If bestP >= 4 Then
        mR(ST_VERIF, i) = VERIFICA
        note = note & "; potrivire partiala (" & formaBest & ")"
    End If
    mR(ST_OBS, i) = note
End Sub

' Coloana cu numarul randului dintr-un tabel (Pos., Nr.): rar tastata in SAP.
Private Function EsteColoanaNumarare(ByVal nume As String) As Boolean
    Dim baza As String

    SablonLogica.IndexTabel nume, baza
    Select Case LCase$(Trim$(baza))
        Case "pos", "pos.", "position", "nr", "nr.", "no", "no.", "#", "item", "lfd. nr.", "lfd nr", "poz", "poz."
            EsteColoanaNumarare = True
    End Select
End Function

' Tranzactie scrisa fara CTRL+/ inainte (de ex. "va01" tastat in SAP Easy Access, unde
' cursorul era deja in caseta de comanda): robotul deschide intai caseta, cu un pas CTRL+/.
Private Sub AdaugaComanda()
    Dim S() As Variant, nS As Long
    Dim i As Long, c As Long
    Dim areComanda As Boolean

    ReDim S(1 To ST_NR_COL, 1 To 2 * mNR + 1)
    For i = 1 To mNR
        If CStr(mR(ST_ACT, i)) = "TEXT" And CStr(mR(ST_CLASA, i)) = "TRANZ" Then
            areComanda = False
            If i > 1 Then
                If CStr(mR(ST_ACT, i - 1)) = "TASTE" Then areComanda = (UltimaTasta(CStr(mR(ST_VAL, i - 1))) = "CTRL+/")
            End If
            If Not areComanda Then
                nS = nS + 1
                For c = 1 To ST_NR_COL
                    S(c, nS) = ""
                Next c
                S(ST_FER, nS) = mR(ST_FER, i)
                S(ST_TITLU, nS) = mR(ST_TITLU, i)
                S(ST_VAZUT, nS) = mR(ST_VAZUT, i)
                S(ST_ACT, nS) = "TASTE"
                S(ST_VAL, nS) = "CTRL+/"
                S(ST_MOD, nS) = "tastat"
                S(ST_SURSA, nS) = "inregistrare"
                S(ST_OBS, nS) = "caseta de comanda, inainte de tranzactie"
            End If
        End If
        nS = nS + 1
        For c = 1 To ST_NR_COL
            S(c, nS) = mR(c, i)
        Next c
    Next i
    mR = S
    mNR = nS
End Sub

' Dupa o valoare care umple campul (ZLA3, ZR03), SAP sare singur in campul urmator
' (Automatic TAB): in inregistrare se vede ca un text urmat direct de alt text sau de
' CTRL+A, fara TAB. Acolo pun tasta URMATORUL: robotul nu apasa nimic daca SAP a sarit
' si apasa TAB daca lista de istoric a oprit saltul (sau daca SapSaltAutomat = NU).
' TAB-ul apasat dupa un text cu lista de istoric deschisa e de verificat: fara lista,
' SAP ar fi sarit singur si TAB-ul ar sari un camp.
Private Sub PuneUrmatorul()
    Dim S() As Variant, nS As Long
    Dim i As Long, c As Long, u As Long
    Dim valoare As String

    ReDim S(1 To ST_NR_COL, 1 To 2 * mNR + 1)
    For i = 1 To mNR
        nS = nS + 1
        For c = 1 To ST_NR_COL
            S(c, nS) = mR(c, i)
        Next c
        If CStr(mR(ST_ACT, i)) = "TEXT" And CStr(mR(ST_CLASA, i)) <> "TRANZ" And i < mNR Then
            u = i + 1
            valoare = Trim$(CStr(mR(ST_ORIG, i)))
            If Len(valoare) = 0 Then valoare = Trim$(CStr(mR(ST_VAL, i)))
            If CStr(mR(ST_TITLU, u)) = CStr(mR(ST_TITLU, i)) And CStr(mR(ST_FER, u)) = CStr(mR(ST_FER, i)) Then
                If CStr(mR(ST_ACT, u)) = "TEXT" And CStr(mR(ST_CLASA, u)) <> "TRANZ" And PoateUmpleCampul(valoare) Then
                    ' text dupa text, fara nicio tasta intre ele: SAP a sarit singur in campul urmator
                    nS = nS + 1
                    For c = 1 To ST_NR_COL
                        S(c, nS) = ""
                    Next c
                    S(ST_FER, nS) = mR(ST_FER, i)
                    S(ST_TITLU, nS) = mR(ST_TITLU, i)
                    S(ST_VAZUT, nS) = mR(ST_VAZUT, i)
                    S(ST_ACT, nS) = "TASTE"
                    S(ST_VAL, nS) = "URMATORUL"
                    S(ST_MOD, nS) = "tastat"
                    S(ST_SURSA, nS) = "inregistrare"
                    S(ST_OBS, nS) = "aici SAP a sarit singur in campul urmator (valoarea a umplut campul): " & _
                                    "URMATORUL apasa TAB doar daca SAP nu sare"
                ElseIf CStr(mR(ST_ACT, u)) = "TASTE" And Left$(UCase$(Trim$(CStr(mR(ST_VAL, u)))), 6) = "CTRL+A" And PoateUmpleCampul(valoare) Then
                    mR(ST_VAL, u) = "URMATORUL " & Trim$(CStr(mR(ST_VAL, u)))
                    mR(ST_OBS, u) = Trim$(CStr(mR(ST_OBS, u)) & IIf(Len(CStr(mR(ST_OBS, u))) > 0, "; ", "") & _
                                    "URMATORUL: dupa textul de dinainte SAP a sarit singur in campul urmator")
                ElseIf CStr(mR(ST_LISTA, i)) = "DA" And CStr(mR(ST_ACT, u)) = "TASTE" And Left$(UCase$(Trim$(CStr(mR(ST_VAL, u)))), 3) = "TAB" Then
                    mR(ST_VERIF, u) = VERIFICA
                    mR(ST_OBS, u) = Trim$(CStr(mR(ST_OBS, u)) & IIf(Len(CStr(mR(ST_OBS, u))) > 0, "; ", "") & _
                                    "dupa text era deschisa lista de istoric a SAP: TAB-ul a inchis-o si a trecut mai departe. " & _
                                    "Daca valoarea umple campul, fara lista SAP sare singur si TAB-ul ar sari un camp: " & _
                                    "pune atunci URMATORUL in locul primului TAB")
                End If
            End If
        End If
    Next i
    mR = S
    mNR = nS
End Sub

' Un cod scurt, fara spatii (ZLA3, 0060, ZR03), poate umple campul; un text lung cu
' spatii e mai degraba continuat in acelasi camp (inregistrarea il rupe la pauze).
Private Function PoateUmpleCampul(ByVal v As String) As Boolean
    v = Trim$(v)
    PoateUmpleCampul = (Len(v) >= 1 And Len(v) <= 12 And InStr(v, " ") = 0)
End Function

' Cod de tranzactie tastat in SAP Easy Access (de ex. va01, VF01, SE16N).
Private Function EsteTranzactieTastata(ByVal t As String, ByVal fer As String, ByVal titlu As String) As Boolean
    Dim i As Long, ch As String
    Dim areLitera As Boolean

    t = Trim$(t)
    If UCase$(fer) <> "SAP" Then Exit Function
    If InStr(1, titlu, "Easy Access", vbTextCompare) = 0 Then Exit Function
    If Len(t) < 2 Or Len(t) > 20 Then Exit Function
    ch = UCase$(Left$(t, 1))
    If ch < "A" Or ch > "Z" Then Exit Function
    For i = 1 To Len(t)
        ch = UCase$(Mid$(t, i, 1))
        If ch >= "A" And ch <= "Z" Then
            areLitera = True
        ElseIf Not ((ch >= "0" And ch <= "9") Or ch = "_" Or ch = ".") Then
            Exit Function
        End If
    Next i
    EsteTranzactieTastata = areLitera
End Function

' =====================================================================
'  0. Lista de istoric a SAP in inregistrare
' =====================================================================
' Fereastra listei de istoric a SAP GUI (TypeAheadPopup, clasa Afx:...).
Public Function EsteFereastraIstoric(ByVal titlu As String, ByVal clasa As String) As Boolean
    If StrComp(Trim$(titlu), "TypeAheadPopup", vbTextCompare) <> 0 Then Exit Function
    EsteFereastraIstoric = (StrComp(Left$(Trim$(clasa), 4), "Afx:", vbTextCompare) = 0)
End Function

' Inregistrarile facute inainte de v3.9 au lista de istoric ca fereastra separata: textul
' apare rupt ("0" + "060") si tastele din ea, in alta fereastra. Aici evenimentele din
' lista trec la fereastra SAP de sub ea, bucatile de text se lipesc la loc, iar textul
' primeste nota (EV_DET) ca lista a fost deschisa. Ferestrele listei dispar (nu ajung
' nici in SapClase).
Private Sub CurataListaIstoric(ByRef E As Variant, ByVal nE As Long, ByRef S() As Variant, ByRef nS As Long)
    Dim i As Long, c As Long, j As Long
    Dim tip As String
    Dim curFer As String, curClasa As String, curTitlu As String
    Dim inLista As Boolean, dinLista As Boolean, lipit As Boolean
    Dim ultimText As Long

    ReDim S(1 To IIf(nE > 0, nE, 1), 1 To EV_NR_COL)
    nS = 0
    For i = 1 To nE
        tip = UCase$(Trim$(CStr(E(i, EV_TIP))))
        dinLista = EsteFereastraIstoric(CStr(E(i, EV_TITLU)), CStr(E(i, EV_CLASA)))
        If tip = "FEREASTRA" And dinLista Then
            ' lista s-a deschis peste camp: nu e o fereastra noua
            If Not inLista Then mListeIstoric = mListeIstoric + 1
            inLista = True
        ElseIf tip = "FEREASTRA" And inLista And CStr(E(i, EV_TITLU)) = curTitlu And UCase$(CStr(E(i, EV_FER))) = curFer Then
            ' lista s-a inchis: inapoi in aceeasi fereastra SAP
            inLista = False
        Else
            If tip = "FEREASTRA" Then
                inLista = False
                curFer = UCase$(CStr(E(i, EV_FER)))
                curClasa = CStr(E(i, EV_CLASA))
                curTitlu = CStr(E(i, EV_TITLU))
            End If
            lipit = False
            If tip = "TEXT" And dinLista And ultimText > 0 Then
                ' bucata tastata in lista continua textul de dinainte, in acelasi camp
                lipit = (Len(CStr(S(ultimText, EV_TITLU))) = 0 Or CStr(S(ultimText, EV_TITLU)) = curTitlu)
                For j = ultimText + 1 To nS
                    If UCase$(CStr(S(j, EV_TIP))) <> "ACTIVITATE" Then lipit = False
                Next j
                If lipit Then
                    S(ultimText, EV_VAL) = CStr(S(ultimText, EV_VAL)) & CStr(E(i, EV_VAL))
                    S(ultimText, EV_DET) = DET_LISTA
                End If
            End If
            If Not lipit Then
                nS = nS + 1
                For c = 1 To EV_NR_COL
                    S(nS, c) = E(i, c)
                Next c
                If dinLista Then
                    ' tasta, text sau activitate in lista: sunt in fereastra SAP de sub ea
                    S(nS, EV_FER) = curFer
                    S(nS, EV_CLASA) = curClasa
                    S(nS, EV_TITLU) = curTitlu
                    If tip = "TEXT" Then S(nS, EV_DET) = DET_LISTA
                End If
                If tip = "TEXT" Then ultimText = nS
            End If
            If tip <> "TEXT" And tip <> "ACTIVITATE" Then ultimText = 0
        End If
    Next i
End Sub

' Modelul are macar o tranzactie din inregistrare? Daca nu, e alt flux (de ex. VA01 +
' VF01 fata de /RB4R/SD_SO_CR + VF04 + V.21) si alinierea ar amesteca pasii: lucrez
' fara model. Intoarce motivul ("" = modelul se potriveste sau nu pot sti).
Private Function ModelNepotrivit(ByRef Model As Variant, ByVal nModel As Long) As String
    Dim i As Long, j As Long
    Dim tr As String, tm As String, t As String, v As String, ant As String
    Dim parti() As String

    tr = ";"
    For i = 1 To mNR
        If CStr(mR(ST_ACT, i)) = "TEXT" And CStr(mR(ST_CLASA, i)) = "TRANZ" Then
            t = NumeTranzactie(CStr(mR(ST_VAL, i)))
            If Len(t) > 0 And InStr(tr, ";" & t & ";") = 0 Then tr = tr & t & ";"
        End If
    Next i
    tm = ";"
    For j = 1 To nModel
        If UCase$(Trim$(CStr(Model(j, ST_ACT)))) = "TEXT" Then
            v = Trim$(CStr(Model(j, ST_VAL)))
            ant = ""
            If j > 1 Then ant = UltimaTasta(CStr(Model(j - 1, ST_VAL)))
            If ant = "CTRL+/" Or LCase$(Left$(v, 2)) = "/n" Or LCase$(Left$(v, 2)) = "/o" Then
                t = NumeTranzactie(v)
                If Len(t) > 0 And InStr(tm, ";" & t & ";") = 0 Then tm = tm & t & ";"
            End If
        End If
    Next j
    If Len(tr) <= 1 Or Len(tm) <= 1 Then Exit Function

    parti = Split(Mid$(tr, 2, Len(tr) - 2), ";")
    For i = LBound(parti) To UBound(parti)
        If InStr(tm, ";" & parti(i) & ";") > 0 Then Exit Function
    Next i
    ModelNepotrivit = "modelul are alte tranzactii (" & Replace(Mid$(tm, 2, Len(tm) - 2), ";", ", ") & _
                      ") decat inregistrarea (" & Replace(Mid$(tr, 2, Len(tr) - 2), ";", ", ") & ")"
End Function

' Ecranele de facturare au tranzactia in titlu (le recunosc si cand sunt deschise din
' meniu, fara cod tastat). "" = nu stiu.
Public Function BlocDinTitlu(ByVal titlu As String) As String
    Dim t As String

    t = LCase$(titlu)
    If InStr(t, "billing due list") > 0 Or InStr(t, "fakturavorrat") > 0 Then
        BlocDinTitlu = "VF04"
    ElseIf InStr(t, "change billing document") > 0 Then
        BlocDinTitlu = "VF02"
    ElseIf InStr(t, "display billing document") > 0 Or InStr(t, "faktura anzeigen") > 0 Then
        BlocDinTitlu = "VF03"
    ElseIf InStr(t, "create billing document") > 0 Or InStr(t, "overview of billing items") > 0 Or InStr(t, "faktura anlegen") > 0 Then
        BlocDinTitlu = "VF01"
    End If
End Function

' Click in afara ferestrei (coordonate negative)?
Private Function ClickInAfara(ByVal xy As String) As Boolean
    Dim p As Long

    p = InStr(xy, ",")
    If p = 0 Then Exit Function
    ClickInAfara = (Val(Left$(xy, p - 1)) < 0 Or Val(Mid$(xy, p + 1)) < 0)
End Function

' Click in bara de meniu (sus, primele ~22 de puncte ale ferestrei)?
Private Function ClickInMeniu(ByVal xy As String) As Boolean
    Dim p As Long, y As Double

    p = InStr(xy, ",")
    If p = 0 Then Exit Function
    y = Val(Mid$(xy, p + 1))
    ClickInMeniu = (y >= 0 And y <= 22 And Val(Left$(xy, p - 1)) >= 0)
End Function

' Numarul unui document dintr-un text copiat (cel mai lung sir de cifre, minim 5).
Private Function NumarDocument(ByVal s As String) As String
    Dim i As Long, ch As String, cur As String, best As String

    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = ""
        If Len(ch) = 1 And ch >= "0" And ch <= "9" Then
            cur = cur & ch
        Else
            If Len(cur) > Len(best) Then best = cur
            cur = ""
        End If
    Next i
    If Len(best) >= 5 Then NumarDocument = best
End Function

' "/nVA01" -> "VA01"
Public Function NumeTranzactie(ByVal t As String) As String
    t = Trim$(t)
    If LCase$(Left$(t, 2)) = "/n" Or LCase$(Left$(t, 2)) = "/o" Then t = Mid$(t, 3)
    If InStr(t, " ") > 0 Then t = Left$(t, InStr(t, " ") - 1)
    NumeTranzactie = UCase$(t)
End Function

' F3 apasat de mai multe ori pana la ecranul de start -> TASTE_PANA_LA.
Private Sub StrangeF3()
    Dim i As Long, j As Long, k As Long, total As Long
    Dim S() As Variant, nS As Long
    Dim c As Long

    ReDim S(1 To ST_NR_COL, 1 To mNR + 1)
    i = 1
    Do While i <= mNR
        If mR(ST_ACT, i) = "TASTE" And NumarF3(CStr(mR(ST_VAL, i))) > 0 Then
            j = i
            total = 0
            Do While j <= mNR
                If mR(ST_ACT, j) <> "TASTE" Then Exit Do
                k = NumarF3(CStr(mR(ST_VAL, j)))
                If k = 0 Then Exit Do
                total = total + k
                j = j + 1
            Loop
            j = j - 1                       ' ultimul pas cu F3
            nS = nS + 1
            For c = 1 To ST_NR_COL
                S(c, nS) = mR(c, i)
            Next c
            S(ST_ACT, nS) = "TASTE_PANA_LA"
            S(ST_FER, nS) = "SAP"
            S(ST_VAL, nS) = "F3|" & (total + 1)
            S(ST_TITLU, nS) = mR(ST_DUPA_TITLU, j)    ' fereastra la care a ajuns
            S(ST_VAZUT, nS) = mR(ST_DUPA_TITLU, j)
            S(ST_DUPA_FER, nS) = mR(ST_DUPA_FER, j)
            S(ST_DUPA_TITLU, nS) = mR(ST_DUPA_TITLU, j)
            S(ST_OBS, nS) = total & " x F3 in inregistrare, pana la ecranul de start"
            If Len(CStr(mR(ST_DUPA_TITLU, j))) = 0 Then
                S(ST_VERIF, nS) = VERIFICA
                S(ST_OBS, nS) = total & " x F3, dar nu am vazut la ce ecran a ajuns"
            End If
            i = j + 1
        Else
            nS = nS + 1
            For c = 1 To ST_NR_COL
                S(c, nS) = mR(c, i)
            Next c
            i = i + 1
        End If
    Loop

    mR = S
    mNR = nS
    If mNR = 0 Then
        ReDim mR(1 To ST_NR_COL, 1 To 1)
    End If
End Sub

' Unde SAP a lucrat dupa o tasta fara sa schimbe fereastra -> ASTEAPTA_SCHIMBARE.
Private Sub AdaugaAsteptari()
    Dim S() As Variant, nS As Long
    Dim i As Long, c As Long
    Dim d As Double
    Dim aceeasi As Boolean

    ReDim S(1 To ST_NR_COL, 1 To 2 * mNR + 1)
    For i = 1 To mNR
        nS = nS + 1
        For c = 1 To ST_NR_COL
            S(c, nS) = mR(c, i)
        Next c
        d = Num(mR(ST_DURATA, i))
        If mR(ST_ACT, i) = "TASTE" And d >= DURATA_ASTEPTARE Then
            ' fereastra ramane aceeasi (sau nu s-a schimbat deloc pana la pasul urmator)
            aceeasi = (Len(CStr(mR(ST_DUPA_TITLU, i))) = 0)
            If Not aceeasi Then aceeasi = (CStr(mR(ST_DUPA_TITLU, i)) = CStr(mR(ST_TITLU, i)))
            If aceeasi Then
                nS = nS + 1
                For c = 1 To ST_NR_COL
                    S(c, nS) = ""
                Next c
                S(ST_FER, nS) = mR(ST_FER, i)
                S(ST_TITLU, nS) = mR(ST_TITLU, i)
                S(ST_VAZUT, nS) = mR(ST_TITLU, i)
                S(ST_ACT, nS) = "ASTEAPTA_SCHIMBARE"
                S(ST_VAL, nS) = ValoareAsteptare(d)
                S(ST_TIMEOUT, nS) = TimeoutAsteptare(d)
                S(ST_DURATA, nS) = d
                S(ST_SURSA, nS) = "inregistrare"
                S(ST_OBS, nS) = "SAP a lucrat " & Format$(d, "0.0") & " s dupa tasta, fara sa schimbe fereastra"
            End If
        End If
    Next i
    mR = S
    mNR = nS
End Sub

' =====================================================================
'  2. Alinierea cu modelul si propunerea
' =====================================================================
Private Sub Combina(ByRef Model As Variant, ByVal nModel As Long, ByVal timeoutImplicit As Double)
    Dim KR() As Long, nKR As Long, KM() As Long, nKM As Long
    Dim MA() As Long, nMA As Long             ' pasii activi ai modelului
    Dim i As Long, j As Long
    Dim D() As Double, dirn() As Byte
    Dim sc As Double, s1 As Double, s2 As Double, s3 As Double
    Dim opT() As String, opI() As Long, opJ() As Long, nOp As Long
    Dim k As Long, bloc As String

    ' pasii activi ai modelului
    ReDim MA(1 To nModel + 1)
    For j = 1 To nModel
        If UCase$(Trim$(CStr(Model(j, ST_ACTIV)))) <> "NU" And Len(Trim$(CStr(Model(j, ST_ACT)))) > 0 Then
            nMA = nMA + 1
            MA(nMA) = j
        End If
    Next j

    ' pasii "cu taste" se aliniaza; asteptarile, exportul si clipboardul ii urmeaza
    ReDim KR(1 To mNR + 1)
    For i = 1 To mNR
        If EstePasCuTaste(CStr(mR(ST_ACT, i))) Then
            nKR = nKR + 1
            KR(nKR) = i
        End If
    Next i
    ReDim KM(1 To nMA + 1)
    For j = 1 To nMA
        If EstePasCuTaste(CStr(Model(MA(j), ST_ACT))) Then
            nKM = nKM + 1
            KM(nKM) = j                         ' indice in MA
        End If
    Next j

    ' Needleman-Wunsch
    ReDim D(0 To nKR, 0 To nKM)
    ReDim dirn(0 To nKR, 0 To nKM)
    For i = 1 To nKR
        D(i, 0) = D(i - 1, 0) + GOL
        dirn(i, 0) = 2
    Next i
    For j = 1 To nKM
        D(0, j) = D(0, j - 1) + GOL
        dirn(0, j) = 3
    Next j
    For i = 1 To nKR
        For j = 1 To nKM
            s1 = D(i - 1, j - 1) + Similaritate(KR(i), Model, MA, KM(j))
            s2 = D(i - 1, j) + GOL
            s3 = D(i, j - 1) + GOL
            If s1 >= s2 And s1 >= s3 Then
                D(i, j) = s1
                dirn(i, j) = 1
            ElseIf s2 >= s3 Then
                D(i, j) = s2
                dirn(i, j) = 2
            Else
                D(i, j) = s3
                dirn(i, j) = 3
            End If
        Next j
    Next i

    ' drumul inapoi, apoi inversat
    ReDim opT(1 To nKR + nKM + 1)
    ReDim opI(1 To nKR + nKM + 1)
    ReDim opJ(1 To nKR + nKM + 1)
    i = nKR
    j = nKM
    Do While i > 0 Or j > 0
        nOp = nOp + 1
        If i > 0 And j > 0 And dirn(i, j) = 1 Then
            sc = Similaritate(KR(i), Model, MA, KM(j))
            If sc >= PRAG_PERECHE Then
                opT(nOp) = "P"
                opI(nOp) = i
                opJ(nOp) = j
            Else
                ' prea diferiti ca sa fie acelasi pas: unul nou si unul lipsa
                opT(nOp) = "M"
                opJ(nOp) = j
                nOp = nOp + 1
                opT(nOp) = "R"
                opI(nOp) = i
            End If
            i = i - 1
            j = j - 1
        ElseIf i > 0 And (j = 0 Or dirn(i, j) = 2) Then
            opT(nOp) = "R"
            opI(nOp) = i
            i = i - 1
        Else
            opT(nOp) = "M"
            opJ(nOp) = j
            j = j - 1
        End If
    Loop

    ReDim mP(1 To ST_NR_COL, 1 To 2 * (mNR + nMA) + 4)
    mNP = 0
    bloc = ""
    If nMA > 0 Then bloc = CStr(Model(MA(1), ST_BLOC))

    ' pasii modelului dinaintea primului pas cu taste
    If nKM > 0 Then
        For k = 1 To KM(1) - 1
            AdaugaUrmasModel Model, MA(k), 0, 0, 0, timeoutImplicit, True
        Next k
    End If

    For k = nOp To 1 Step -1
        Select Case opT(k)
            Case "P"
                bloc = CStr(Model(MA(KM(opJ(k))), ST_BLOC))
                AdaugaPereche KR(opI(k)), Model, MA(KM(opJ(k))), timeoutImplicit
                AdaugaUrmasi Model, MA, nMA, KM, nKM, opJ(k), KR, nKR, opI(k), timeoutImplicit
            Case "R"
                AdaugaDinInregistrare KR(opI(k)), bloc, timeoutImplicit
                AdaugaUrmasiInregistrare KR, nKR, opI(k), bloc, timeoutImplicit
            Case "M"
                bloc = CStr(Model(MA(KM(opJ(k))), ST_BLOC))
                AdaugaDinModelLipsa Model, MA(KM(opJ(k)))
                AdaugaUrmasiModelLipsa Model, MA, nMA, KM, nKM, opJ(k)
        End Select
    Next k
End Sub

Private Function EstePasCuTaste(ByVal act As String) As Boolean
    Select Case UCase$(Trim$(act))
        Case "TASTE", "TEXT", "TASTE_PANA_LA", "CITESTE", "TASTE_DACA_APARE"
            EstePasCuTaste = True
    End Select
End Function

' Cat de mult seamana pasul inregistrat r cu pasul modelului (indice in MA).
Private Function Similaritate(ByVal r As Long, ByRef Model As Variant, ByRef MA() As Long, ByVal jm As Long) As Double
    Dim s As Double
    Dim actR As String, actM As String, valR As String, valM As String
    Dim titluM As String
    Dim rm As Long

    rm = MA(jm)
    actR = CStr(mR(ST_ACT, r))
    actM = UCase$(Trim$(CStr(Model(rm, ST_ACT))))
    valR = CStr(mR(ST_VAL, r))
    valM = UCase$(Trim$(CStr(Model(rm, ST_VAL))))
    titluM = Trim$(CStr(Model(rm, ST_TITLU)))

    If actR = actM Then
        s = 3
    ElseIf (actR = "TASTE" And actM = "TASTE_PANA_LA") Or (actR = "TASTE_PANA_LA" And actM = "TASTE") Then
        s = 1
    Else
        s = -3
    End If

    If UCase$(CStr(mR(ST_FER, r))) = UCase$(Trim$(CStr(Model(rm, ST_FER)))) Then s = s + 1 Else s = s - 1

    If Len(titluM) > 0 And ContineVarianta(CStr(mR(ST_VAZUT, r)), titluM) Then
        s = s + 4
    Else
        s = s + 3 * SimilaritateCuvinte(FragmentEcran(TitluFaraSistem(CStr(mR(ST_VAZUT, r)))), titluM)
    End If

    If actR = "TEXT" And actM = "TEXT" Then
        If CStr(mR(ST_CLASA, r)) = ClasaModel(Model, rm) Then
            s = s + 3
            If CStr(mR(ST_CLASA, r)) = "TRANZ" And StrComp(Trim$(valR), Trim$(CStr(Model(rm, ST_VAL))), vbTextCompare) = 0 Then s = s + 2
        End If
    ElseIf actR = "TASTE_PANA_LA" And actM = "TASTE_PANA_LA" Then
        s = s + 2
    ElseIf actR <> "TEXT" And actM <> "TEXT" Then
        If CStr(mR(ST_MOD, r)) <> "click" And CStr(mR(ST_MOD, r)) <> "meniu" Then
            If Schelet(valR) = Schelet(valM) Then
                s = s + 3
                If Comprima(Extinde(valR)) = Comprima(Extinde(valM)) Then s = s + 1
            ElseIf UltimaTasta(valR) = UltimaTasta(valM) Then
                s = s + 1
            End If
        End If
    End If
    Similaritate = s
End Function

' Pas gasit si in model si in inregistrare.
Private Sub AdaugaPereche(ByVal r As Long, ByRef Model As Variant, ByVal rm As Long, ByVal timeoutImplicit As Double)
    Dim n As Long
    Dim note As String, titluM As String, vazut As String, valM As String, valR As String
    Dim clasaR As String
    Dim maxim As Long, tr As Long
    Dim intarziere As Double, tm As Double

    n = PasNou(mP, mNP)
    CopiazaModel Model, rm, n
    mP(ST_SURSA, n) = "amandoua"
    mP(ST_VAZUT, n) = mR(ST_VAZUT, r)
    mP(ST_DURATA, n) = mR(ST_DURATA, r)
    mP(ST_MOD, n) = mR(ST_MOD, r)
    mP(ST_CLASA, n) = mR(ST_CLASA, r)
    mP(ST_DUPA_FER, n) = mR(ST_DUPA_FER, r)
    mP(ST_DUPA_TITLU, n) = mR(ST_DUPA_TITLU, r)
    mP(ST_INTARZIERE, n) = mR(ST_INTARZIERE, r)
    mP(ST_CAPTURA, n) = mR(ST_CAPTURA, r)

    titluM = Trim$(CStr(Model(rm, ST_TITLU)))
    vazut = CStr(mR(ST_VAZUT, r))
    valM = Trim$(CStr(Model(rm, ST_VAL)))
    valR = CStr(mR(ST_VAL, r))

    ' fereastra
    If UCase$(CStr(mR(ST_FER, r))) <> UCase$(Trim$(CStr(Model(rm, ST_FER)))) Then
        mP(ST_FER, n) = mR(ST_FER, r)
        AdaugaNota note, "fereastra " & mR(ST_FER, r) & " (in model: " & Model(rm, ST_FER) & ")"
    End If

    ' titlul: daca titlul modelului se potriveste si aici, il pastrez (e scurt si stabil)
    If Len(titluM) > 0 And Not ContineVarianta(vazut, titluM) Then
        mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(vazut))
        AdaugaNota note, "titlu '" & mP(ST_TITLU, n) & "' (in model: '" & titluM & "')"
    End If

    Select Case UCase$(Trim$(CStr(Model(rm, ST_ACT))))
        Case "TASTE_PANA_LA"
            mP(ST_ACT, n) = "TASTE_PANA_LA"
            maxim = MaximPanaLa(valM)
            tr = 0
            If CStr(mR(ST_ACT, r)) = "TASTE_PANA_LA" Then tr = MaximPanaLa(valR)
            If tr > maxim Then maxim = tr
            mP(ST_VAL, n) = TastePanaLa(valM) & "|" & maxim
            If CStr(mR(ST_ACT, r)) = "TASTE_PANA_LA" Then
                ' tinta: ecranul la care s-a ajuns in inregistrare
                If Len(CStr(mR(ST_TITLU, r))) > 0 And Not ContineVarianta(CStr(mR(ST_TITLU, r)), titluM) Then
                    mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(CStr(mR(ST_TITLU, r))))
                    AdaugaNota note, "ajunge la '" & mP(ST_TITLU, n) & "' (in model: '" & titluM & "')"
                Else
                    mP(ST_TITLU, n) = titluM
                End If
                AdaugaNota note, Replace(CStr(mR(ST_OBS, r)), " in inregistrare, pana la ecranul de start", " in inregistrare")
            Else
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "in inregistrare: " & valR
            End If

        Case "TEXT"
            mP(ST_ACT, n) = "TEXT"
            clasaR = CStr(mR(ST_CLASA, r))
            If clasaR = "CAMP" Then
                mP(ST_VAL, n) = valR
                If StrComp(valR, valM, vbTextCompare) <> 0 Then AdaugaNota note, "in model: '" & valM & "'"
                AdaugaNota note, CStr(mR(ST_OBS, r))
                If CStr(mR(ST_VERIF, r)) = VERIFICA Then mP(ST_VERIF, n) = VERIFICA
            ElseIf clasaR = "TRANZ" Or clasaR = "ALT" Then
                mP(ST_VAL, n) = Trim$(valR)
                If StrComp(Trim$(valR), valM, vbTextCompare) <> 0 Then
                    AdaugaNota note, "text '" & Trim$(valR) & "' (in model: '" & valM & "')"
                End If
                If clasaR = "ALT" Then
                    mP(ST_VERIF, n) = VERIFICA
                    AdaugaNota note, "text fix: robotul il va scrie mereu la fel"
                End If
            ElseIf clasaR = "DATA" And Not EsteDataAzi(valR) Then
                mP(ST_VAL, n) = Trim$(valR)
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "data scrisa altfel decat {AZI} (zz.ll.aaaa): verifica formatul"
            ElseIf clasaR <> ClasaModel(Model, rm) Then
                mP(ST_VAL, n) = ValoarePentruClasa(clasaR, valR)
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "alt fel de text decat in model: '" & ScurtText(valR) & "'"
            Else
                mP(ST_VAL, n) = valM                    ' de ex. {CALE_FISIER}, {AZI}, {NUME_FISIER}_ORDERS_{STAMP}
            End If

        Case Else
            If CStr(mR(ST_ACT, r)) = "TEXT" Then
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "in inregistrare aici s-a scris text: '" & ScurtText(valR) & "'"
            ElseIf CStr(mR(ST_MOD, r)) = "click" Or CStr(mR(ST_MOD, r)) = "meniu" Then
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, CStr(mR(ST_OBS, r)) & ": robotul are nevoie de taste, am pus tastele din model"
            ElseIf CStr(mR(ST_MOD, r)) = "estimat" And Schelet(valR) = Schelet(valM) Then
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "o tasta a fost tinuta apasata (in inregistrare ~" & Comprima(Extinde(valR)) & "): am pastrat numarul din model"
            ElseIf Comprima(Extinde(valR)) <> Comprima(Extinde(valM)) Then
                mP(ST_VAL, n) = Comprima(Extinde(valR))
                AdaugaNota note, "taste " & mP(ST_VAL, n) & " (in model: " & valM & ")"
                If CStr(mR(ST_MOD, r)) = "estimat" Then
                    mP(ST_VERIF, n) = VERIFICA
                    AdaugaNota note, "o tasta a fost tinuta apasata: numarul de repetari e estimat"
                End If
            End If
    End Select

    ' timeout: fereastra pasului a aparut greu in inregistrare
    intarziere = Num(mR(ST_INTARZIERE, r))
    tm = Num(Model(rm, ST_TIMEOUT))
    If tm <= 0 Then tm = timeoutImplicit
    If intarziere > 0 And intarziere * 3 > tm Then
        mP(ST_TIMEOUT, n) = RotunjesteSus(intarziere * 3)
        AdaugaNota note, "fereastra a aparut dupa " & Format$(intarziere, "0.0") & " s: Timeout " & mP(ST_TIMEOUT, n) & " s"
    End If

    PuneNote n, note, CStr(Model(rm, ST_OBS))
End Sub

' Pasii fara taste care urmeaza in model (asteptari, export, clipboard), potriviti
' cu ce s-a vazut dupa pasul inregistrat r.
Private Sub AdaugaUrmasi(ByRef Model As Variant, ByRef MA() As Long, ByVal nMA As Long, ByRef KM() As Long, ByVal nKM As Long, _
                         ByVal jk As Long, ByRef KR() As Long, ByVal nKR As Long, ByVal ik As Long, ByVal timeoutImplicit As Double)
    Dim deLa As Long, panaLa As Long, k As Long, i As Long
    Dim rDeLa As Long, rPanaLa As Long
    Dim r As Long

    r = KR(ik)
    deLa = KM(jk) + 1
    panaLa = nMA
    If jk < nKM Then panaLa = KM(jk + 1) - 1

    rDeLa = r + 1
    rPanaLa = mNR
    If ik < nKR Then rPanaLa = KR(ik + 1) - 1
    ReDim mFolosit(0 To mNR + 1)

    For k = deLa To panaLa
        AdaugaUrmasModel Model, MA(k), MA(KM(jk)), r, rPanaLa, timeoutImplicit, False
    Next k

    ' ce a vazut inregistrarea in plus (asteptari noi, export)
    For i = rDeLa To rPanaLa
        If Not mFolosit(i) Then AdaugaDinInregistrareUrmas i, timeoutImplicit
    Next i
End Sub

' Un pas fara taste din model, dupa pasul inregistrat r (0 = fara pereche).
Private Sub AdaugaUrmasModel(ByRef Model As Variant, ByVal rm As Long, ByVal rmTaste As Long, ByVal r As Long, ByVal rPanaLa As Long, _
                             ByVal timeoutImplicit As Double, ByVal faraPereche As Boolean)
    Dim n As Long, i As Long, gasit As Long
    Dim act As String, note As String, titluM As String
    Dim d As Double, tm As Double
    Dim liniste As Long, rezerva As Long

    n = PasNou(mP, mNP)
    CopiazaModel Model, rm, n
    mP(ST_SURSA, n) = "model"
    act = UCase$(Trim$(CStr(Model(rm, ST_ACT))))
    titluM = Trim$(CStr(Model(rm, ST_TITLU)))
    If faraPereche Or r = 0 Then
        PuneNote n, "", CStr(Model(rm, ST_OBS))
        Exit Sub
    End If
    mP(ST_SURSA, n) = "amandoua"

    ' acelasi fel de pas vazut si in inregistrare, imediat dupa r
    For i = r + 1 To rPanaLa
        If Not mFolosit(i) And CStr(mR(ST_ACT, i)) = act Then
            gasit = i
            Exit For
        End If
    Next i
    If gasit > 0 Then mFolosit(gasit) = True

    Select Case act
        Case "ASTEAPTA_SCHIMBARE", "ASTEAPTA"
            If AceeasiFereastraModel(Model, rm, rmTaste) Then
                ' asteapta in fereastra in care s-au apasat tastele
                mP(ST_FER, n) = mR(ST_FER, r)
                If Len(titluM) > 0 And Not ContineVarianta(CStr(mR(ST_VAZUT, r)), titluM) Then
                    mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(CStr(mR(ST_VAZUT, r))))
                End If
            ElseIf UCase$(CStr(mR(ST_DUPA_FER, r))) = UCase$(Trim$(CStr(Model(rm, ST_FER)))) Then
                ' asteapta fereastra aparuta dupa taste (de ex. un popup)
                mP(ST_FER, n) = mR(ST_DUPA_FER, r)
                If Len(titluM) = 0 Or Not ContineVarianta(CStr(mR(ST_DUPA_TITLU, r)), titluM) Then
                    mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(CStr(mR(ST_DUPA_TITLU, r))))
                    AdaugaNota note, "fereastra '" & mP(ST_TITLU, n) & "' (in model: '" & titluM & "')"
                End If
            Else
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "in model aici apare fereastra '" & titluM & "'; in inregistrare n-am vazut-o"
            End If
            If act = "ASTEAPTA_SCHIMBARE" Then
                d = Num(mR(ST_DURATA, r))
                If gasit > 0 Then
                    If Num(mR(ST_DURATA, gasit)) > d Then d = Num(mR(ST_DURATA, gasit))
                End If
                If d > 0 Then
                    mP(ST_DURATA, n) = d
                    DesparteAsteptare CStr(Model(rm, ST_VAL)), liniste, rezerva
                    If RotunjesteSus100(d * 1500) > rezerva Then
                        rezerva = RotunjesteSus100(d * 1500)
                        mP(ST_VAL, n) = liniste & "|" & rezerva
                        AdaugaNota note, "SAP a lucrat " & Format$(d, "0.0") & " s: rezerva " & rezerva & " ms"
                    Else
                        AdaugaNota note, "SAP a lucrat " & Format$(d, "0.0") & " s"
                    End If
                    tm = Num(Model(rm, ST_TIMEOUT))
                    If tm <= 0 Then tm = timeoutImplicit
                    If d * 5 > tm Then
                        mP(ST_TIMEOUT, n) = RotunjesteSus(d * 5)
                        AdaugaNota note, "Timeout " & mP(ST_TIMEOUT, n) & " s"
                    End If
                Else
                    AdaugaNota note, "in inregistrare nu am vazut SAP lucrand aici: raman valorile din model"
                End If
            End If

        Case "EXPORT"
            If gasit > 0 Then
                AdaugaNota note, "exportul s-a deschis in Excel dupa " & Format$(Num(mR(ST_INTARZIERE, gasit)), "0.0") & " s (" & mR(ST_VAL, gasit) & ")"
            Else
                mP(ST_VERIF, n) = VERIFICA
                AdaugaNota note, "nu am vazut exportul deschis in Excel in inregistrare"
            End If

        Case Else
            ' CLIPBOARD, PAUZA: ca in model
    End Select

    PuneNote n, note, CStr(Model(rm, ST_OBS))
End Sub

' Pasul fara taste al modelului asteapta in aceeasi fereastra ca pasul lui cu taste?
Private Function AceeasiFereastraModel(ByRef Model As Variant, ByVal rm As Long, ByVal rmTaste As Long) As Boolean
    If rmTaste <= 0 Then Exit Function
    If UCase$(Trim$(CStr(Model(rm, ST_FER)))) <> UCase$(Trim$(CStr(Model(rmTaste, ST_FER)))) Then Exit Function
    AceeasiFereastraModel = (StrComp(Trim$(CStr(Model(rm, ST_TITLU))), Trim$(CStr(Model(rmTaste, ST_TITLU))), vbTextCompare) = 0)
End Function

' Pas cu taste vazut doar in inregistrare.
Private Sub AdaugaDinInregistrare(ByVal r As Long, ByVal bloc As String, ByVal timeoutImplicit As Double)
    Dim n As Long, c As Long
    Dim note As String

    n = PasNou(mP, mNP)
    For c = 1 To ST_NR_COL
        mP(c, n) = mR(c, r)
    Next c
    mP(ST_ACTIV, n) = "DA"
    mP(ST_BLOC, n) = bloc
    mP(ST_SURSA, n) = "inregistrare"
    mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(CStr(mR(ST_TITLU, r))))
    If CStr(mR(ST_ACT, r)) = "TEXT" Then mP(ST_VAL, n) = ValoarePentruClasa(CStr(mR(ST_CLASA, r)), CStr(mR(ST_VAL, r)))
    If Not mFaraModel Then
        mP(ST_VERIF, n) = VERIFICA
        AdaugaNota note, "pas nou: nu exista in model"
    End If
    Select Case CStr(mR(ST_MOD, r))
        Case "click"
            mP(ST_VERIF, n) = VERIFICA
            AdaugaNota note, CStr(mR(ST_OBS, r)) & ": robotul nu da click, scrie tastele (de ex. TAB*3 sau ENTER)"
        Case "dublu-click", "meniu"
            mP(ST_VERIF, n) = VERIFICA
            AdaugaNota note, CStr(mR(ST_OBS, r))
        Case Else
            AdaugaNota note, CStr(mR(ST_OBS, r))
    End Select
    If CStr(mR(ST_ACT, r)) = "TEXT" And CStr(mR(ST_CLASA, r)) = "ALT" And mFaraModel Then
        mP(ST_VERIF, n) = VERIFICA
        AdaugaNota note, "text fix: robotul il scrie mereu la fel (nu l-am gasit in formular)"
        If Len(CStr(mR(ST_VAL, r))) >= 8 Then
            AdaugaNota note, "verifica-l pe captura: la tastare rapida inregistrarea poate inversa doua litere"
        End If
    End If
    If Num(mR(ST_INTARZIERE, r)) * 3 > timeoutImplicit Then
        mP(ST_TIMEOUT, n) = RotunjesteSus(Num(mR(ST_INTARZIERE, r)) * 3)
        AdaugaNota note, "fereastra a aparut dupa " & Format$(Num(mR(ST_INTARZIERE, r)), "0.0") & " s"
    End If
    mP(ST_OBS, n) = ""
    PuneNote n, note, ""
End Sub

Private Sub AdaugaUrmasiInregistrare(ByRef KR() As Long, ByVal nKR As Long, ByVal ik As Long, ByVal bloc As String, ByVal timeoutImplicit As Double)
    Dim i As Long, panaLa As Long

    panaLa = mNR
    If ik < nKR Then panaLa = KR(ik + 1) - 1
    For i = KR(ik) + 1 To panaLa
        AdaugaDinInregistrareUrmas i, timeoutImplicit
        mP(ST_BLOC, mNP) = bloc
    Next i
End Sub

' Asteptare sau export vazut doar in inregistrare.
Private Sub AdaugaDinInregistrareUrmas(ByVal i As Long, ByVal timeoutImplicit As Double)
    Dim n As Long, c As Long
    Dim note As String

    n = PasNou(mP, mNP)
    For c = 1 To ST_NR_COL
        mP(c, n) = mR(c, i)
    Next c
    mP(ST_ACTIV, n) = "DA"
    If n > 1 Then mP(ST_BLOC, n) = mP(ST_BLOC, n - 1)
    mP(ST_SURSA, n) = "inregistrare"
    ' titlul fara "SID(sesiune)/client": alta sesiune (PPT(2)) are alt inceput de titlu
    If Len(CStr(mR(ST_TITLU, i))) > 0 Then mP(ST_TITLU, n) = FragmentEcran(TitluFaraSistem(CStr(mR(ST_TITLU, i))))
    If CStr(mR(ST_ACT, i)) = "EXPORT" Then
        mP(ST_VERIF, n) = VERIFICA
        mP(ST_VAL, n) = mR(ST_VAL, i) & ";B;COMENZI"
        AdaugaNota note, "export nou, fara pereche in model: verifica numele, coloana si ce citeste (COMENZI/FACTURI)"
    ElseIf Not mFaraModel Then
        mP(ST_VERIF, n) = VERIFICA
        AdaugaNota note, "asteptare noua, fata de model"
    End If
    AdaugaNota note, CStr(mR(ST_OBS, i))
    mP(ST_OBS, n) = ""
    PuneNote n, note, ""
End Sub

' Pas cu taste din model care nu apare in inregistrare: il pastrez, dar inactiv.
Private Sub AdaugaDinModelLipsa(ByRef Model As Variant, ByVal rm As Long)
    Dim n As Long

    n = PasNou(mP, mNP)
    CopiazaModel Model, rm, n
    mP(ST_ACTIV, n) = "NU"
    mP(ST_SURSA, n) = "model"
    mP(ST_VERIF, n) = VERIFICA
    PuneNote n, "nu apare in inregistrare: l-am dezactivat", CStr(Model(rm, ST_OBS))
End Sub

Private Sub AdaugaUrmasiModelLipsa(ByRef Model As Variant, ByRef MA() As Long, ByVal nMA As Long, _
                                   ByRef KM() As Long, ByVal nKM As Long, ByVal jk As Long)
    Dim k As Long, panaLa As Long, n As Long, act As String

    panaLa = nMA
    If jk < nKM Then panaLa = KM(jk + 1) - 1
    For k = KM(jk) + 1 To panaLa
        act = UCase$(Trim$(CStr(Model(MA(k), ST_ACT))))
        n = PasNou(mP, mNP)
        CopiazaModel Model, MA(k), n
        mP(ST_SURSA, n) = "model"
        ' asteptarile pasului lipsa nu mai au rost; exportul si clipboardul raman, de verificat
        If act = "ASTEAPTA_SCHIMBARE" Or act = "ASTEAPTA" Or act = "PAUZA" Then
            mP(ST_ACTIV, n) = "NU"
            PuneNote n, "pasul dinainte nu apare in inregistrare: dezactivat", CStr(Model(MA(k), ST_OBS))
        Else
            mP(ST_VERIF, n) = VERIFICA
            PuneNote n, "pasul dinainte nu apare in inregistrare", CStr(Model(MA(k), ST_OBS))
        End If
    Next k
End Sub

' =====================================================================
'  2b. Fara model (pasii vin doar din inregistrare)
'   - blocul fiecarui pas = tranzactia in care e (VA01, VF01...);
'   - salvarea (CTRL+S / F11) intr-o tranzactie VA* creeaza COMANDA, in VF* FACTURA:
'     tastele de dinainte raman in pasul lor, salvarea devine un pas separat;
'   - un numar fix tastat dupa o salvare (de ex. comanda creata in inregistrare)
'     se dezactiveaza: robotul l-ar scrie mereu la fel.
' =====================================================================
Private Sub DupaInregistrare()
    Dim S() As Variant, nS As Long
    Dim i As Long, c As Long, k As Long
    Dim bloc As String, taste As String, inainte As String, dela As String, tip As String, b As String
    Dim parti() As String
    Dim creat As Boolean, salvat As Boolean

    ' blocurile: tranzactia tastata; ecranele de facturare deschise din meniu (fara cod
    ' tastat) se recunosc dupa titlu (Create Billing Document = VF01 ...)
    bloc = ""
    For i = 1 To mNP
        If CStr(mP(ST_ACT, i)) = "TEXT" And CStr(mP(ST_CLASA, i)) = "TRANZ" Then
            bloc = NumeTranzactie(CStr(mP(ST_VAL, i)))
            If i > 1 Then
                If CStr(mP(ST_ACT, i - 1)) = "TASTE" And UltimaTasta(CStr(mP(ST_VAL, i - 1))) = "CTRL+/" Then mP(ST_BLOC, i - 1) = bloc
            End If
        Else
            b = BlocDinTitlu(CStr(mP(ST_VAZUT, i)))
            If Len(b) > 0 And b <> bloc Then bloc = b
        End If
        mP(ST_BLOC, i) = bloc
        ' CITESTE: factura in ecranele de facturare, altfel comanda
        If CStr(mP(ST_ACT, i)) = "CITESTE" Then mP(ST_VAL, i) = IIf(Left$(bloc, 2) = "VF", "FACTURA", "COMANDA")
    Next i

    ' click dupa care SAP s-a intors la ecranul de start al tranzactiei: a fost salvarea
    ' (discheta din bara de unelte); robotul apasa CTRL+S
    For i = 1 To mNP
        If CStr(mP(ST_MOD, i)) = "click" And Len(Trim$(CStr(mP(ST_VAL, i)))) = 0 Then
            If DupaSalvare(CStr(mP(ST_VAZUT, i)), CStr(mP(ST_DUPA_TITLU, i))) Then
                mP(ST_VAL, i) = "CTRL+S"
                mP(ST_VERIF, i) = VERIFICA
                mP(ST_OBS, i) = CStr(mP(ST_OBS, i)) & "; dupa click SAP s-a intors la ecranul de start: " & _
                                "a fost salvarea (discheta), robotul apasa CTRL+S"
            Else
                b = BlocDinTitlu(CStr(mP(ST_DUPA_TITLU, i)))
                If Len(b) > 0 And b <> BlocDinTitlu(CStr(mP(ST_VAZUT, i))) Then
                    mP(ST_OBS, i) = CStr(mP(ST_OBS, i)) & "; dupa click s-a deschis " & b & _
                                    ": robotul poate ajunge acolo din tastatura cu CTRL+/, /n" & b & ", ENTER"
                End If
            End If
        End If
    Next i

    ' salvarea: pas separat, cu Creeaza
    ReDim S(1 To ST_NR_COL, 1 To 2 * mNP + 2)
    For i = 1 To mNP
        tip = ""
        k = 0
        If CStr(mP(ST_ACT, i)) = "TASTE" And Len(Trim$(CStr(mP(ST_CREEAZA, i)))) = 0 Then
            parti = Split(Extinde(CStr(mP(ST_VAL, i))), " ")
            For k = LBound(parti) To UBound(parti)
                If parti(k) = "CTRL+S" Or parti(k) = "F11" Then Exit For
            Next k
            If k <= UBound(parti) Then
                Select Case UCase$(Left$(CStr(mP(ST_BLOC, i)), 2))
                    Case "VA": tip = "COMANDA"
                    Case "VF": tip = "FACTURA"
                End Select
            End If
        End If
        If Len(tip) > 0 Then
            inainte = ""
            dela = ""
            For c = LBound(parti) To UBound(parti)
                If c < k Then
                    inainte = inainte & " " & parti(c)
                Else
                    dela = dela & " " & parti(c)
                End If
            Next c
            If Len(Trim$(inainte)) > 0 Then
                nS = nS + 1
                For c = 1 To ST_NR_COL
                    S(c, nS) = mP(c, i)
                Next c
                S(ST_VAL, nS) = Comprima(Trim$(inainte))
                S(ST_DURATA, nS) = ""
                S(ST_DUPA_FER, nS) = ""
                S(ST_DUPA_TITLU, nS) = ""
            End If
            nS = nS + 1
            For c = 1 To ST_NR_COL
                S(c, nS) = mP(c, i)
            Next c
            S(ST_VAL, nS) = Comprima(Trim$(dela))
            S(ST_CREEAZA, nS) = tip
            S(ST_OBS, nS) = "salvarea creeaza " & tip & " (in modul Test robotul se opreste inainte)" & _
                            IIf(Len(CStr(mP(ST_OBS, i))) > 0, "; " & CStr(mP(ST_OBS, i)), "")
            If Len(Trim$(inainte)) > 0 Then S(ST_INTARZIERE, nS) = ""
        Else
            nS = nS + 1
            For c = 1 To ST_NR_COL
                S(c, nS) = mP(c, i)
            Next c
        End If
    Next i
    mP = S
    mNP = nS

    ' din VA in VF fara Ctrl+S (de ex. meniul Sales document > Billing): pasul de
    ' dinainte a salvat comanda
    For i = 2 To mNP
        If Left$(CStr(mP(ST_BLOC, i)), 2) = "VF" And Left$(CStr(mP(ST_BLOC, i - 1)), 2) = "VA" Then
            If CStr(mP(ST_CLASA, i)) <> "TRANZ" And Not (CStr(mP(ST_ACT, i)) = "TASTE" And UltimaTasta(CStr(mP(ST_VAL, i))) = "CTRL+/") Then
                salvat = False
                For k = i - 1 To 1 Step -1
                    If CStr(mP(ST_BLOC, k)) <> CStr(mP(ST_BLOC, i - 1)) Then Exit For
                    If CStr(mP(ST_CREEAZA, k)) = "COMANDA" Then salvat = True
                Next k
                If Not salvat Then
                    For k = i - 1 To 1 Step -1
                        If CStr(mP(ST_ACT, k)) = "TASTE" Then
                            mP(ST_CREEAZA, k) = "COMANDA"
                            mP(ST_VERIF, k) = VERIFICA
                            mP(ST_OBS, k) = CStr(mP(ST_OBS, k)) & IIf(Len(CStr(mP(ST_OBS, k))) > 0, "; ", "") & _
                                            "de aici s-a ajuns in facturare fara Ctrl+S: pasul acesta a salvat comanda " & _
                                            "(de ex. meniul Sales document > Billing). In modul Test robotul se opreste inainte"
                            Exit For
                        End If
                    Next k
                End If
            End If
        End If
    Next i

    ' numere fixe tastate dupa o salvare
    creat = False
    For i = 1 To mNP
        If Len(Trim$(CStr(mP(ST_CREEAZA, i)))) > 0 Then creat = True
        If creat And CStr(mP(ST_ACT, i)) = "TEXT" And CStr(mP(ST_CLASA, i)) = "NUMERE" Then
            mP(ST_ACTIV, i) = "NU"
            mP(ST_VERIF, i) = VERIFICA
            mP(ST_OBS, i) = "numar fix tastat dupa salvare (probabil documentul creat in inregistrare): " & _
                            "robotul l-ar scrie mereu la fel, asa ca l-am dezactivat. In VF01 SAP propune singur ultima comanda creata." & _
                            IIf(Len(CStr(mP(ST_OBS, i))) > 0, "  |  " & CStr(mP(ST_OBS, i)), "")
        End If
    Next i
End Sub

' Dupa pas, SAP a ajuns la ecranul de start al tranzactiei (asa se intoarce dupa salvare).
Private Function DupaSalvare(ByVal vazut As String, ByVal dupa As String) As Boolean
    If Len(vazut) = 0 Or Len(dupa) = 0 Then Exit Function
    If EsteEcranStart(vazut) Then Exit Function
    DupaSalvare = EsteEcranStart(dupa)
End Function

Private Function EsteEcranStart(ByVal titlu As String) As Boolean
    EsteEcranStart = (InStr(1, titlu, "Initial Screen", vbTextCompare) > 0 Or _
                      InStr(1, titlu, "Create Billing Document", vbTextCompare) > 0 Or _
                      InStr(1, titlu, "Einstiegsbild", vbTextCompare) > 0)
End Function

' =====================================================================
'  2c. Ocoluri: siruri lungi de taste de navigare in acelasi ecran, fara
'  text, ENTER sau alta tasta intre ele (TAB prin zeci de coloane, CTRL+TAB
'  in cerc). De obicei cautai ceva; le marchez de verificat, nu le schimb.
'  Sirul se numara peste pasi (inregistrarea il rupe cand SAP redeseneaza)
'  si in interiorul unui pas ("ENTER TAB*25 CTRL+TAB*2 RIGHT*5 ENTER").
' =====================================================================
Private Sub MarcheazaOcoluri()
    Dim i As Long, k As Long
    Dim parti() As String
    Dim total As Long, ctrlTab As Long
    Dim pasi As String, titlu As String

    For i = 1 To mNP
        If CStr(mP(ST_ACT, i)) = "ASTEAPTA_SCHIMBARE" Then
            ' SAP a lucrat intre taste: acelasi drum
        ElseIf CStr(mP(ST_ACT, i)) = "TASTE" And CStr(mP(ST_SURSA, i)) = "inregistrare" And _
               Len(Trim$(CStr(mP(ST_VAL, i)))) > 0 And (Len(pasi) = 0 Or CStr(mP(ST_TITLU, i)) = titlu) Then
            titlu = CStr(mP(ST_TITLU, i))
            parti = Split(Extinde(CStr(mP(ST_VAL, i))), " ")
            For k = LBound(parti) To UBound(parti)
                If Len(parti(k)) > 0 Then
                    If EsteTastaNavigare(parti(k)) Then
                        total = total + 1
                        If parti(k) = "CTRL+TAB" Then ctrlTab = ctrlTab + 1
                        If InStr(pasi, ";" & i & ";") = 0 Then pasi = pasi & IIf(Len(pasi) = 0, ";", "") & i & ";"
                    Else
                        InchideOcol pasi, total, ctrlTab
                    End If
                End If
            Next k
        Else
            InchideOcol pasi, total, ctrlTab
        End If
    Next i
    InchideOcol pasi, total, ctrlTab
End Sub

' Sirul de navigare s-a terminat: daca e lung, marchez pasii lui; apoi o iau de la capat.
Private Sub InchideOcol(ByRef pasi As String, ByRef total As Long, ByRef ctrlTab As Long)
    Dim parti() As String
    Dim k As Long, n As Long
    Dim nota As String

    If (total >= OCOL_TASTE Or ctrlTab >= OCOL_CTRL_TAB) And Len(pasi) > 2 Then
        nota = "ocol? " & total & " taste de navigare la rand" & IIf(ctrlTab > 0, " (" & ctrlTab & " x CTRL+TAB)", "") & _
               ", fara sa scrii nimic: probabil cautai ceva. Pastreaza doar drumul spre campul urmator " & _
               "(numara-l pe capturi); pasii in plus pune-i pe Activ = NU"
        parti = Split(Mid$(pasi, 2, Len(pasi) - 2), ";")
        For k = LBound(parti) To UBound(parti)
            n = CLng(Val(parti(k)))
            If n > 0 Then
                If InStr(CStr(mP(ST_OBS, n)), "ocol?") = 0 Then
                    mP(ST_VERIF, n) = VERIFICA
                    mP(ST_OBS, n) = CStr(mP(ST_OBS, n)) & IIf(Len(CStr(mP(ST_OBS, n))) > 0, "  |  ", "") & nota
                End If
            End If
        Next k
    End If
    pasi = ""
    total = 0
    ctrlTab = 0
End Sub

Private Function EsteTastaNavigare(ByVal t As String) As Boolean
    Select Case t
        Case "TAB", "SHIFT+TAB", "CTRL+TAB", "CTRL+SHIFT+TAB", "SHIFT+CTRL+TAB", "UP", "DOWN", "LEFT", "RIGHT", _
             "CTRL+LEFT", "CTRL+RIGHT", "CTRL+UP", "CTRL+DOWN", "HOME", "END", "PGUP", "PGDN"
            EsteTastaNavigare = True
    End Select
End Function

' =====================================================================
'  3. Setarile propuse pentru sistemul nou
' =====================================================================
Private Sub PropuneConfig(ByRef E As Variant, ByVal nE As Long, ByRef acum As Variant, ByRef cfg() As Variant, ByRef nCfg As Long)
    Dim i As Long, k As Long
    Dim sid As String, celMai As String, exemplu As String
    Dim sids() As String, nr() As Long, nS As Long
    Dim claseSap As String, clasePopup As String, cl As String
    Dim maxFer As Double, maxExp As Double, d As Double

    ReDim cfg(1 To 6, 1 To 3)
    nCfg = 0
    ReDim sids(1 To nE + 1)
    ReDim nr(1 To nE + 1)

    For i = 1 To nE
        If UCase$(CStr(E(i, EV_TIP))) = "FEREASTRA" Then
            sid = SidDinTitlu(CStr(E(i, EV_TITLU)))
            If Len(sid) > 0 Then
                For k = 1 To nS
                    If sids(k) = sid Then Exit For
                Next k
                If k > nS Then
                    nS = nS + 1
                    sids(nS) = sid
                    If Len(exemplu) = 0 Then exemplu = CStr(E(i, EV_TITLU))
                End If
                nr(k) = nr(k) + 1
            End If
            cl = CStr(E(i, EV_CLASA))
            If UCase$(CStr(E(i, EV_FER))) = "POPUP" Then
                If Len(cl) > 0 And Not InListaBara(cl, clasePopup) Then clasePopup = clasePopup & IIf(Len(clasePopup) > 0, "|", "") & cl
            ElseIf UCase$(CStr(E(i, EV_FER))) = "SAP" Then
                If Len(cl) > 0 And Not InListaBara(cl, claseSap) Then claseSap = claseSap & IIf(Len(claseSap) > 0, "|", "") & cl
            End If
        End If
    Next i

    k = 0
    For i = 1 To nS
        If nr(i) > k Then
            k = nr(i)
            celMai = sids(i)
        End If
    Next i
    If Len(celMai) > 0 Then
        AdaugaCfg cfg, nCfg, "SapTitluContine", celMai, "SID-ul din titlurile ferestrelor SAP (de ex. '" & exemplu & "')" & _
                  IIf(nS > 1, "; am vazut si alte sisteme: " & JoinPrimele(sids, nS), "")
    End If
    If Len(claseSap) > 0 And Not AceleasiClase(claseSap, CStr(acum(1))) Then
        AdaugaCfg cfg, nCfg, "SapClase", claseSap, "clasa ferestrei principale SAP vazuta in inregistrare (acum: " & acum(1) & ")"
    End If
    If Len(clasePopup) > 0 And Not AceleasiClase(clasePopup, CStr(acum(2))) Then
        AdaugaCfg cfg, nCfg, "PopupClase", clasePopup, "clasele popup-urilor vazute in inregistrare (acum: " & acum(2) & ")"
    End If

    ' timeout-uri: cat de greu au aparut ferestrele si exporturile
    For i = 1 To mNR
        d = Num(mR(ST_INTARZIERE, i))
        If CStr(mR(ST_ACT, i)) = "EXPORT" Then
            If d > maxExp Then maxExp = d
        ElseIf d > maxFer Then
            maxFer = d
        End If
    Next i
    If maxFer * 2 > Num(acum(3)) Then
        AdaugaCfg cfg, nCfg, "TimeoutSec", CStr(RotunjesteSus(maxFer * 2)), _
                  "cea mai lenta fereastra a aparut dupa " & Format$(maxFer, "0.0") & " s (acum: " & acum(3) & " s)"
    End If
    If maxExp * 2 > Num(acum(4)) Then
        AdaugaCfg cfg, nCfg, "TimeoutExportSec", CStr(RotunjesteSus(maxExp * 2)), _
                  "exportul s-a deschis in Excel dupa " & Format$(maxExp, "0.0") & " s (acum: " & acum(4) & " s)"
    End If
End Sub

Private Sub AdaugaCfg(ByRef cfg() As Variant, ByRef nCfg As Long, ByVal cheie As String, ByVal valoare As String, ByVal motiv As String)
    nCfg = nCfg + 1
    cfg(nCfg, 1) = cheie
    cfg(nCfg, 2) = valoare
    cfg(nCfg, 3) = motiv
End Sub

' =====================================================================
'  Unelte pentru texte si taste (publice: le folosesc si testele)
' =====================================================================

' "PHL(1)/011 SAP Easy Access" -> "SAP Easy Access"
Public Function TitluFaraSistem(ByVal t As String) As String
    Dim p As Long, q As Long

    t = Trim$(t)
    p = InStr(t, ")/")
    If p > 1 And p < 20 Then
        If InStr(Left$(t, p), "(") > 1 Then
            q = InStr(p, t, " ")
            If q > 0 Then t = Mid$(t, q + 1) Else t = ""
        End If
    End If
    TitluFaraSistem = Trim$(t)
End Function

' "PHL(1)/011 SAP Easy Access" -> "PHL"
Public Function SidDinTitlu(ByVal t As String) As String
    Dim p As Long, q As Long, s As String

    t = Trim$(t)
    p = InStr(t, "(")
    q = InStr(t, ")/")
    If p > 1 And q > p And q < 20 Then
        s = Left$(t, p - 1)
        If InStr(s, " ") = 0 Then SidDinTitlu = s
    End If
End Function

' Numele ecranului, fara ce urmeaza dupa " - " (de ex. "User Menu For ...").
Public Function FragmentEcran(ByVal t As String) As String
    Dim p As Long

    t = Trim$(t)
    p = InStr(t, " - ")
    If p > 1 Then t = Left$(t, p - 1)
    FragmentEcran = Trim$(t)
End Function

' Titlul contine una din variantele din lista (despartite prin |)?
Public Function ContineVarianta(ByVal titlu As String, ByVal lista As String) As Boolean
    Dim parti() As String
    Dim i As Long

    parti = Split(lista, "|")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If InStr(1, titlu, Trim$(parti(i)), vbTextCompare) > 0 Then
                ContineVarianta = True
                Exit Function
            End If
        End If
    Next i
End Function

' Cate cuvinte au in comun doua titluri (0..1).
Public Function SimilaritateCuvinte(ByVal a As String, ByVal b As String) As Double
    Dim wa() As String, wb() As String
    Dim i As Long, j As Long, comune As Long, na As Long, nb As Long

    wa = Split(Trim$(LCase$(CurataPunctuatie(a))), " ")
    wb = Split(Trim$(LCase$(CurataPunctuatie(b))), " ")
    For i = LBound(wa) To UBound(wa)
        If Len(wa(i)) > 0 Then na = na + 1
    Next i
    For j = LBound(wb) To UBound(wb)
        If Len(wb(j)) > 0 Then nb = nb + 1
    Next j
    If na = 0 Or nb = 0 Then Exit Function
    For i = LBound(wa) To UBound(wa)
        If Len(wa(i)) > 0 Then
            For j = LBound(wb) To UBound(wb)
                If wa(i) = wb(j) Then
                    comune = comune + 1
                    Exit For
                End If
            Next j
        End If
    Next i
    SimilaritateCuvinte = comune / (na + nb - comune)
End Function

Private Function CurataPunctuatie(ByVal s As String) As String
    Dim i As Long, ch As String, r As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or AscW(ch) > 127 Then
            r = r & ch
        Else
            r = r & " "
        End If
    Next i
    Do While InStr(r, "  ") > 0
        r = Replace(r, "  ", " ")
    Loop
    CurataPunctuatie = r
End Function

' "TAB TAB TAB ENTER" -> "TAB*3 ENTER"
Public Function Comprima(ByVal taste As String) As String
    Dim parti() As String
    Dim i As Long, n As Long
    Dim ultim As String, r As String

    parti = Split(Trim$(taste), " ")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then
            If parti(i) = ultim Then
                n = n + 1
            Else
                If Len(ultim) > 0 Then r = r & " " & ultim & IIf(n > 1, "*" & n, "")
                ultim = parti(i)
                n = 1
            End If
        End If
    Next i
    If Len(ultim) > 0 Then r = r & " " & ultim & IIf(n > 1, "*" & n, "")
    Comprima = Trim$(r)
End Function

' "TAB*3 ENTER" -> "TAB TAB TAB ENTER"
Public Function Extinde(ByVal taste As String) As String
    Dim parti() As String
    Dim i As Long, k As Long, n As Long, p As Long
    Dim r As String, nume As String

    parti = Split(UCase$(Trim$(taste)), " ")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then
            p = InStr(parti(i), "*")
            If p > 0 Then
                nume = Left$(parti(i), p - 1)
                n = Val(Mid$(parti(i), p + 1))
                If n < 1 Then n = 1
            Else
                nume = parti(i)
                n = 1
            End If
            For k = 1 To n
                r = r & " " & nume
            Next k
        End If
    Next i
    Extinde = Trim$(r)
End Function

' "CTRL+TAB*2 TAB*3 ENTER" -> "CTRL+TAB TAB ENTER" (fara numarul de repetari)
Public Function Schelet(ByVal taste As String) As String
    Dim parti() As String
    Dim i As Long, p As Long
    Dim r As String, ultim As String, nume As String

    parti = Split(UCase$(Trim$(taste)), " ")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then
            nume = parti(i)
            p = InStr(nume, "*")
            If p > 0 Then nume = Left$(nume, p - 1)
            If nume <> ultim Then
                r = r & " " & nume
                ultim = nume
            End If
        End If
    Next i
    Schelet = Trim$(r)
End Function

Public Function UltimaTasta(ByVal taste As String) As String
    Dim s As String
    Dim p As Long

    s = Schelet(taste)
    p = InStrRev(s, " ")
    If p > 0 Then s = Mid$(s, p + 1)
    UltimaTasta = s
End Function

' "F3", "F3*2", "F3 F3" -> numarul de F3; altceva -> 0
Public Function NumarF3(ByVal taste As String) As Long
    Dim parti() As String
    Dim i As Long, n As Long

    parti = Split(Extinde(taste), " ")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then
            If parti(i) <> "F3" Then
                NumarF3 = 0
                Exit Function
            End If
            n = n + 1
        End If
    Next i
    NumarF3 = n
End Function

Private Function MaximPanaLa(ByVal valoare As String) As Long
    Dim p As Long

    p = InStr(valoare, "|")
    If p > 0 Then MaximPanaLa = Val(Mid$(valoare, p + 1)) Else MaximPanaLa = 5
End Function

Private Function TastePanaLa(ByVal valoare As String) As String
    Dim p As Long

    p = InStr(valoare, "|")
    If p > 0 Then TastePanaLa = Trim$(Left$(valoare, p - 1)) Else TastePanaLa = Trim$(valoare)
End Function

' Ce fel de text: TRANZ (in caseta de comanda), CALE, DATA, NUMERE, FISIER, ALT.
Public Function ClasaText(ByVal text As String, ByVal dupaComanda As Boolean, ByVal fer As String, ByVal titlu As String) As String
    Dim t As String

    t = Trim$(text)
    If dupaComanda Then
        ClasaText = "TRANZ"
    ElseIf (LCase$(Left$(t, 2)) = "/n" Or LCase$(Left$(t, 2)) = "/o") And Len(t) > 2 And InStr(t, " ") = 0 Then
        ClasaText = "TRANZ"
    ElseIf Len(t) = 0 Then
        ClasaText = "ALT"
    ElseIf EsteNumere(t) Then
        ClasaText = "NUMERE"
    ElseIf EsteCale(t) Then
        ClasaText = "CALE"
    ElseIf EsteData(t) Then
        ClasaText = "DATA"
    ElseIf InStr(1, t, "_ORDERS_", vbTextCompare) > 0 Or InStr(1, t, "_INVOICES_", vbTextCompare) > 0 Then
        ClasaText = "FISIER"
    ElseIf UCase$(fer) = "POPUP" And (InStr(1, titlu, "Export", vbTextCompare) > 0 Or InStr(1, titlu, "Save", vbTextCompare) > 0 Or _
                                     InStr(1, titlu, "Salv", vbTextCompare) > 0 Or InStr(1, titlu, "Speicher", vbTextCompare) > 0) Then
        ClasaText = "FISIER"
    Else
        ClasaText = "ALT"
    End If
End Function

' Clasa textului din model: dupa {...} si dupa pasul de dinainte (CTRL+/).
Private Function ClasaModel(ByRef Model As Variant, ByVal rm As Long) As String
    Dim k As Long
    Dim v As String

    v = UCase$(Trim$(CStr(Model(rm, ST_VAL))))
    If InStr(v, "{CALE_FISIER}") > 0 Then
        ClasaModel = "CALE"
    ElseIf InStr(v, "{AZI}") > 0 Then
        ClasaModel = "DATA"
    ElseIf InStr(v, "{NUME_FISIER}") > 0 Or InStr(v, "{STAMP}") > 0 Then
        ClasaModel = "FISIER"
    ElseIf InStr(v, "{COMENZI}") > 0 Or InStr(v, "{FACTURI}") > 0 Then
        ClasaModel = "NUMERE"
    ElseIf InStr(v, "{F:") > 0 Then
        ClasaModel = "CAMP"
    Else
        ' pasul activ de dinainte apasa CTRL+/ ?
        ClasaModel = "ALT"
        For k = rm - 1 To 1 Step -1
            If UCase$(Trim$(CStr(Model(k, ST_ACTIV)))) <> "NU" And Len(Trim$(CStr(Model(k, ST_ACT)))) > 0 Then
                If UCase$(Trim$(CStr(Model(k, ST_ACT)))) = "TASTE" And UltimaTasta(CStr(Model(k, ST_VAL))) = "CTRL+/" Then
                    ClasaModel = "TRANZ"
                End If
                Exit For
            End If
        Next k
    End If
End Function

' Valoarea pentru un text fara pereche in model.
Private Function ValoarePentruClasa(ByVal clasa As String, ByVal text As String) As String
    Select Case clasa
        Case "CALE":    ValoarePentruClasa = "{CALE_FISIER}"
        Case "DATA":    ValoarePentruClasa = IIf(EsteDataAzi(text), "{AZI}", Trim$(text))
        Case "FISIER"
            If InStr(1, text, "_INVOICES_", vbTextCompare) > 0 Then
                ValoarePentruClasa = "{NUME_FISIER}_INVOICES_{STAMP}"
            ElseIf InStr(1, text, "_ORDERS_", vbTextCompare) > 0 Then
                ValoarePentruClasa = "{NUME_FISIER}_ORDERS_{STAMP}"
            Else
                ValoarePentruClasa = "{NUME_FISIER}_EXPORT_{STAMP}"
            End If
        Case Else:      ValoarePentruClasa = Trim$(text)
    End Select
End Function

Public Function EsteCale(ByVal t As String) As Boolean
    If Len(t) < 5 Then Exit Function
    If Not (Mid$(t, 2, 2) = ":\" Or Left$(t, 2) = "\\") Then Exit Function
    EsteCale = (InStrRev(t, ".") > InStrRev(t, "\"))
End Function

Public Function EsteNumere(ByVal t As String) As Boolean
    Dim i As Long, ch As String, cifre As Long

    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            cifre = cifre + 1
        ElseIf ch <> vbCr And ch <> vbLf And ch <> " " And ch <> "," And ch <> ";" Then
            Exit Function
        End If
    Next i
    EsteNumere = (cifre >= 5)
End Function

' O data calendaristica (oricare): cifre si separatori, 6-10 caractere.
Public Function EsteData(ByVal t As String) As Boolean
    Dim i As Long, ch As String, cifre As Long, sep As Long

    t = Trim$(t)
    If Len(t) < 6 Or Len(t) > 10 Then Exit Function
    If EsteDataAzi(t) Then
        EsteData = True
        Exit Function
    End If
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            cifre = cifre + 1
        ElseIf ch = "." Or ch = "/" Or ch = "-" Then
            sep = sep + 1
        Else
            Exit Function
        End If
    Next i
    EsteData = (sep = 2 And cifre >= 6)
End Function

' Data inregistrarii, in formatul pe care il scrie {AZI} (zz.ll.aaaa)?
Public Function EsteDataAzi(ByVal t As String) As Boolean
    EsteDataAzi = (Trim$(t) = Format$(mData, "dd") & "." & Format$(mData, "mm") & "." & Format$(mData, "yyyy"))
End Function

Public Sub SeteazaData(ByVal d As Date)
    mData = d
End Sub

' "MT 820_INVOICES_20261111_225434 - Excel" -> "MT 820_INVOICES_20261111_225434"
Public Function FisierDinTitluExcel(ByVal titlu As String) As String
    Dim p As Long, s As String

    s = Trim$(titlu)
    p = InStrRev(s, " - ")
    If p > 1 Then s = Left$(s, p - 1)
    s = Replace(s, "  [Compatibility Mode]", "")
    s = Replace(s, " [Compatibility Mode]", "")
    s = Replace(s, " [Read-Only]", "")
    s = Trim$(s)
    p = InStrRev(s, ".")
    If p > 1 And Len(s) - p <= 4 Then s = Left$(s, p - 1)
    ' doar exporturile: nume cu _ (de ex. X_ORDERS_...), nu robotul insusi
    If InStr(1, s, "Robot SAP", vbTextCompare) > 0 Or InStr(s, "_") = 0 Then s = ""
    FisierDinTitluExcel = s
End Function

' Asteptare noua: dupa cat a lucrat SAP (s) -> "liniste|rezerva" ca in model.
Public Function ValoareAsteptare(ByVal d As Double) As String
    If d < 0.8 Then
        ValoareAsteptare = "250|800"
    ElseIf d < 2.5 Then
        ValoareAsteptare = "800|" & MaxL(3000, RotunjesteSus100(d * 2000))
    Else
        ValoareAsteptare = "3000|" & MaxL(10000, RotunjesteSus100(d * 3000))
    End If
End Function

Public Function TimeoutAsteptare(ByVal d As Double) As Long
    If d < 0.8 Then
        TimeoutAsteptare = 30
    ElseIf d < 2.5 Then
        TimeoutAsteptare = 120
    Else
        TimeoutAsteptare = MaxL(300, RotunjesteSus(d * 60))
    End If
End Function

Private Sub DesparteAsteptare(ByVal v As String, ByRef liniste As Long, ByRef rezerva As Long)
    Dim p As Long

    p = InStr(v, "|")
    If p > 0 Then
        liniste = Val(Left$(v, p - 1))
        rezerva = Val(Mid$(v, p + 1))
    Else
        liniste = Val(v)
        rezerva = 0
    End If
End Sub

' =====================================================================
'  Interne
' =====================================================================
Private Function PasNou(ByRef S() As Variant, ByRef n As Long) As Long
    Dim c As Long

    n = n + 1
    If n > UBound(S, 2) Then
        ReDim Preserve S(1 To ST_NR_COL, 1 To 2 * n)
    End If
    For c = 1 To ST_NR_COL
        S(c, n) = ""
    Next c
    PasNou = n
End Function

Private Sub CopiazaModel(ByRef Model As Variant, ByVal rm As Long, ByVal n As Long)
    Dim c As Long

    For c = 1 To 10
        mP(c, n) = Model(rm, c)
    Next c
    If Len(Trim$(CStr(mP(ST_ACTIV, n)))) = 0 Then mP(ST_ACTIV, n) = "DA"
    mP(ST_OBS, n) = ""
End Sub

Private Sub AdaugaNota(ByRef note As String, ByVal text As String)
    If Len(text) = 0 Then Exit Sub
    If Len(note) > 0 Then note = note & "; "
    note = note & text
End Sub

' Observatii: intai ce a dedus interpretorul, apoi observatia din model.
Private Sub PuneNote(ByVal n As Long, ByVal note As String, ByVal obsVeche As String)
    Dim s As String

    s = note
    If Len(Trim$(obsVeche)) > 0 Then
        If Len(s) > 0 Then s = s & "  |  "
        s = s & "model: " & Trim$(obsVeche)
    End If
    mP(ST_OBS, n) = s
End Sub

Private Function ScurtText(ByVal s As String) As String
    s = Replace(Replace(s, vbCr, " "), vbLf, " ")
    If Len(s) > 40 Then s = Left$(s, 40) & "..."
    ScurtText = s
End Function

Private Function InListaBara(ByVal element As String, ByVal lista As String) As Boolean
    InListaBara = (InStr(1, "|" & lista & "|", "|" & element & "|", vbTextCompare) > 0)
End Function

Private Function AceleasiClase(ByVal vazute As String, ByVal acum As String) As Boolean
    Dim parti() As String
    Dim i As Long

    parti = Split(vazute, "|")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 And Not InListaBara(parti(i), acum) Then Exit Function
    Next i
    AceleasiClase = True
End Function

Private Function JoinPrimele(ByRef a() As String, ByVal n As Long) As String
    Dim i As Long, s As String

    For i = 1 To n
        If i > 5 Then Exit For
        s = s & IIf(Len(s) > 0, ", ", "") & a(i)
    Next i
    JoinPrimele = s
End Function

Private Function RotunjesteSus(ByVal x As Double) As Long
    RotunjesteSus = -Int(-x)
End Function

Private Function RotunjesteSus100(ByVal x As Double) As Long
    RotunjesteSus100 = -Int(-x / 100) * 100
End Function

Private Function Zecimi(ByVal x As Double) As Double
    Zecimi = Int(x * 10 + 0.5) / 10
End Function

' Numar dintr-o celula: deja numar, sau text cu cifre; altfel 0.
Private Function Num(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        If Len(Trim$(CStr(v))) > 0 Then Num = CDbl(v)
    End If
End Function

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

' ---------------------------------------------------------------------
'  Pasi la 5 s: un pas TASTE care incepe cu URMATORUL continua textul
'  pasului de dinainte (decide daca SAP a sarit singur in campul urmator
'  sau daca lista de istoric l-a oprit). Nu se desparte de el prin pauza
'  si readucerea SAP in fata: acestea inchid lista de istoric, iar
'  URMATORUL ar crede ca SAP a sarit, cand cursorul e tot in camp.
' ---------------------------------------------------------------------
Public Function PasLipitDeAnterior(ByVal act As String, ByVal valoare As String) As Boolean
    Dim v As String
    Dim p As Long

    If UCase$(Trim$(act)) <> "TASTE" Then Exit Function
    v = UCase$(Trim$(valoare))
    p = InStr(v, " ")
    If p > 0 Then v = Left$(v, p - 1)
    p = InStr(v, "*")
    If p > 0 Then v = Left$(v, p - 1)
    PasLipitDeAnterior = (v = "URMATORUL")
End Function

' ---------------------------------------------------------------------
'  Facturare fara efect (v3.70): dupa un pas care creeaza facturi
'  (Creeaza = FACTURA, de ex. F9 in VF04), asteptarea nu a vazut nicio
'  schimbare pe ecran. SAP nu a facturat nimic, iar V.21 ar da facturile
'  rularii de dinainte (AFC0004896, 25.11.2026): robotul se opreste.
' ---------------------------------------------------------------------
Public Function FacturareFaraEfect(ByVal creeazaAnterior As String, ByVal faraSchimbare As Boolean) As Boolean
    FacturareFaraEfect = (DupaPasCuFacturi(creeazaAnterior) And faraSchimbare)
End Function

' Pasul de dinainte creeaza facturi: asteptarea de dupa el decide "nimic" abia la Timeout sec al
' pasului, nu la rezerva (o facturare lunga, cu mouse-ul in alta parte, nu arata clepsidra).
Public Function DupaPasCuFacturi(ByVal creeazaAnterior As String) As Boolean
    DupaPasCuFacturi = (UCase$(Trim$(creeazaAnterior)) = "FACTURA")
End Function

' ---------------------------------------------------------------------
'  v4.09 (PT, Approval Framework: Notification dupa ALT+S B; AFC0008280,
'  02.12.2026). Utilizatorul: TAB duce focusul pe bifa verde, ENTER o
'  apasa; SAP salveaza comanda si incearca facturarea (VF01). Comanda
'  blocata: VF01 ramane pe "Create Billing Document" ("No billing documents
'  were generated"). Intre timp fereastra SAP Logon poate veni in fata
'  (atunci robotul se oprise la 'SAP Logon 800').
' ---------------------------------------------------------------------
' Tastele pe fereastra Approval Framework: la prima apasare TAB ENTER; apoi doar ENTER (focusul e deja pe
' bifa verde, inca un TAB l-ar muta pe alt buton).
Public Function TasteApprovalFramework(ByVal apasarePeFereastra As Long) As String
    If apasarePeFereastra <= 1 Then
        TasteApprovalFramework = "TAB ENTER"
    Else
        TasteApprovalFramework = "ENTER"
    End If
End Function

' Fereastra SAP Logon (lista conexiunilor, de ex. "SAP Logon 800"), nu o sesiune SAP?
Public Function EsteTitluSapLogon(ByVal titlu As String) As Boolean
    EsteTitluSapLogon = (StrComp(Left$(Trim$(titlu), 9), "SAP Logon", vbTextCompare) = 0)
End Function

' Ecranul SAP de dupa Approval Framework: DUPA_APPROVAL_BLOCAT (VF01 Create Billing Document, fara factura),
' DUPA_APPROVAL_FACTURARE (Overview of Billing Items) sau "" (alt ecran: SAP inca lucreaza).
Public Function EcranDupaApproval(ByVal titlu As String) As String
    If InStr(1, titlu, ECRAN_VF01_FACTURARE, vbTextCompare) > 0 Then
        EcranDupaApproval = DUPA_APPROVAL_FACTURARE
    ElseIf InStr(1, titlu, ECRAN_VF01_BLOCAT, vbTextCompare) > 0 Then
        EcranDupaApproval = DUPA_APPROVAL_BLOCAT
    End If
End Function
