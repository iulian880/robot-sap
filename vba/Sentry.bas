Attribute VB_Name = "Sentry"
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
'  Sentry - SENTRY MODE. Butonul din Panou tine robotul de paza: la
'  fiecare minut verifica legatura cu ServiceNow (Edge-ul robotului,
'  driverul, sesiunea WebDriver, logarea), la 2 minute citeste listele
'  tale (Config SentryListe) si scrie in Log tichetele noi (v3.80).
'  v3.81: in modul Real ia singur tichetele tale Open si pe cele New /
'  Open nealocate (Assign to me), unul cate unul, cel mai vechi primul,
'  doar cu ecranul deblocat, dupa SentryInactivMin minute fara mouse si
'  tastatura si dupa un anunt de SentryAnuntSec secunde (Nu = amana).
'  Tichetele alocate altcuiva nu se ating. Un tichet incercat nu se mai
'  reia pana nu se schimba in ServiceNow. Pauza: dupa o oprire a
'  rularii sau dupa 3 tichete la rand cu probleme; butonul reia.
'  In modul Test, Sentry doar citeste. Diagnostic: doar citire.
'  v4.04: cand robotul sta si nu ai atins mouse-ul sau tastatura de 20 s,
'  pregateste din timp cel mult SentryPregatite (4) tichete din capul
'  cozii, doar citire: starea si numerele din ServiceNow, formularul in
'  Downloads\RobotSAP-pregatite, recunoasterea lui (Excel) sau OCR-ul in
'  fundal (PDF scanat), credit note si aprobarea EP1. Robotul ia apoi
'  formularul (si OCR-ul) de acolo. Un tichet cu problema: in Log, in
'  meniu si (Config NotificareMail) pe mail; in Real nu se ia.
'  Logica pura: BrowserLogica (ClasificaSentry, PrimulDinCoadaSentry,
'  SariteDupaCautare...). Doar Windows (Application.OnTime, user32).
' =====================================================================

Private Const MACRO_TIC As String = "Sentry.Tic"
Private Const SECUNDE_VERIFICARE As Long = 60
Private Const SECUNDE_DUPA_TICHET As Long = 5
Private Const MINUTE_CAUTARE As Long = 2
Private Const MINUTE_SEMN As Long = 30
Private Const MINUTE_AMANARE As Long = 10
Private Const MAX_PROBLEME_LA_RAND As Long = 3
Private Const SECUNDE_INACTIV_PREGATIRE As Long = 20     ' v4.04: pregatirea din timp doar dupa atatea secunde fara mouse
Private Const MINUTE_OCR_PREGATIRE As Long = 4           ' v4.04: OCR-ul din fundal fara rezultat dupa atat: il face robotul
Private Const PAS_JURNAL As String = "Sentry"
Private Const TITLU_DIAG As String = "Robot SAP - Diagnostic Sentry"
Private Const TITLU_ANUNT As String = "Robot SAP - SENTRY MODE"
Private Const DESKTOP_SWITCHDESKTOP As Long = &H100
Private Const SPI_GETSCREENSAVERRUNNING As Long = &H72

Private Type LASTINPUTINFO
    cbSize As Long
    dwTime As Long
End Type

Private Declare PtrSafe Function SentryOpenInputDesktop Lib "user32" Alias "OpenInputDesktop" (ByVal dwFlags As Long, _
    ByVal fInherit As Long, ByVal dwDesiredAccess As Long) As LongPtr
Private Declare PtrSafe Function SentrySwitchDesktop Lib "user32" Alias "SwitchDesktop" (ByVal hDesktop As LongPtr) As Long
Private Declare PtrSafe Function SentryCloseDesktop Lib "user32" Alias "CloseDesktop" (ByVal hDesktop As LongPtr) As Long
Private Declare PtrSafe Function SentryUltimaAtingere Lib "user32" Alias "GetLastInputInfo" (ByRef plii As LASTINPUTINFO) As Long
Private Declare PtrSafe Function SentryTick Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare PtrSafe Function SentryParametri Lib "user32" Alias "SystemParametersInfoW" (ByVal uAction As Long, _
    ByVal uParam As Long, ByRef pvParam As Long, ByVal fWinIni As Long) As Long

Private mActiv As Boolean
Private mPauza As Boolean            ' v3.81: verificarile continua, tichetele nu (butonul reia)
Private mInCiclu As Boolean          ' o verificare e in lucru (OnTime nu porneste alta peste ea)
Private mUrmatoarea As Date          ' cand e programata urmatoarea verificare (0 = niciuna)
Private mUltimaVerificare As Date
Private mUltimaCautare As Date
Private mUltimulSemn As Date
Private mAmanatPana As Date          ' v3.81: ai raspuns Nu la anunt: nimic pana atunci
Private mLegatura As String          ' "OK" sau motivul ultimei verificari nereusite ("" = inca nu am verificat)
Private mEroareListe As String       ' ultima problema la citirea listelor ("" = merg)
Private mClasificate As String       ' ultima cautare reusita (BrowserLogica.ClasificaSentry)
Private mSarite As String            ' v3.81: tichetele deja incercate ("NUMAR=sys_updated_on" pe randuri)
Private mAsteptare As String         ' v3.81: de ce nu incepe acum un tichet (in Log doar cand se schimba)
Private mRezumat As String
Private mInfoListe As String         ' v3.81: pe randuri, pentru meniu: "titlul|cate tichete" al fiecarei liste citite
Private mCautari As Long
Private mProcesate As Long
Private mProblemeLaRand As Long
Private mPregatite As String         ' v4.04: tichetele pregatite din timp (BrowserLogica.PunePregatireSentry)
Private mAnuntate As String          ' v4.04: problemele de pregatire deja anuntate ("NUMAR|sys_updated_on" pe randuri)
Private mOcrPornit As Object         ' v4.04: numar -> ora la care a pornit OCR-ul lui in fundal (Scripting.Dictionary)

' ---------------------------------------------------------------------
'  Starea, pentru butonul din Panou (Pupitru.RedaSentry)
' ---------------------------------------------------------------------
Public Function Activ() As Boolean
    Activ = mActiv
End Function

Public Function InPauza() As Boolean
    InPauza = mActiv And mPauza
End Function

' Pornit, dar legatura sau citirea listelor nu merge acum (butonul se face rosu).
Public Function Problema() As Boolean
    Problema = mActiv And ((Len(mLegatura) > 0 And mLegatura <> "OK") Or Len(mEroareListe) > 0)
End Function

' Ora ultimei verificari ("hh:nn"; "" inainte de prima).
Public Function OraVerificare() As String
    If mUltimaVerificare > 0 Then OraVerificare = Format$(mUltimaVerificare, "hh:nn")
End Function

' ---------------------------------------------------------------------
'  Pornire / pauza / oprire
' ---------------------------------------------------------------------
' v3.81: butonul SENTRY MODE din Panou deschide meniul: porneste / opreste / reia, fiecare lista (bifata = o urmaresc si
' procesez tichetele din ea; clic = o pornesti sau o opresti) si Diagnostic Sentry.
Public Sub Meniu()
    Dim linkuri As Variant
    Dim m As String
    Dim i As Long

    If mActiv And mPauza Then
        m = "Reia SENTRY MODE (din pauza)|Sentry.Comuta" & vbLf & "Opreste SENTRY MODE|Sentry.OpresteDinMeniu"
    ElseIf mActiv Then
        m = "Opreste SENTRY MODE|Sentry.Comuta"
    Else
        m = "Porneste SENTRY MODE|Sentry.Comuta"
    End If
    linkuri = Split(BrowserLogica.LinkuriSentry(Liste()), vbLf)
    For i = LBound(linkuri) To UBound(linkuri)
        If i <= 4 Then m = m & vbLf & EtichetaMeniuLista(i + 1) & "|Sentry.ComutaLista" & (i + 1)
    Next i
    If Len(mPregatite) > 0 Then                     ' v4.04: ce a pregatit din timp (clic = fiecare tichet)
        m = m & vbLf & "P" & Mid$(BrowserLogica.RezumatPregatiteSentry(mPregatite), 2) & "|Sentry.ArataPregatite"
    End If
    m = m & vbLf & "Diagnostic Sentry (doar citire)|Sentry.Diagnostic"
    Pupitru.ArataMeniu m
End Sub

Public Sub OpresteDinMeniu()
    Opreste "meniul SENTRY MODE"
End Sub

Public Sub ComutaLista1()
    ComutaLista 1
End Sub

Public Sub ComutaLista2()
    ComutaLista 2
End Sub

Public Sub ComutaLista3()
    ComutaLista 3
End Sub

Public Sub ComutaLista4()
    ComutaLista 4
End Sub

Public Sub ComutaLista5()
    ComutaLista 5
End Sub

' Porneste / opreste lista nr (Config SentryListeOprite, ramane si dupa inchiderea registrului); urmatoarea verificare
' citeste din nou listele, deci tichetele listei oprite nu se mai iau.
Private Sub ComutaLista(ByVal nr As Long)
    Dim oprite As String

    On Error GoTo Eroare
    oprite = BrowserLogica.ComutaListaSentry(Setari.CfgOptional("SentryListeOprite", ""), nr)
    Setari.CfgSet "SentryListeOprite", oprite
    Setari.InvalideazaCache
    Jurnal.Scrie PAS_JURNAL, NumeLista(nr) & IIf(BrowserLogica.ListaSentryActiva(oprite, nr), _
                 ": pornita de tine (o urmaresc si iau tichetele din ea)", ": oprita de tine (nu o mai citesc si nu iau tichete din ea)")
    mUltimaCautare = 0
    Interfata.Stare "SENTRY: " & NumeLista(nr) & IIf(BrowserLogica.ListaSentryActiva(oprite, nr), " pornita.", " oprita.")
    RedaButon
    Exit Sub
Eroare:
    MsgBox "Nu am putut schimba lista " & nr & ": " & Err.Description, vbExclamation, "Robot SAP - SENTRY MODE"
End Sub

' "Lista 1 (All systems)" sau "Lista 2" (titlul il stiu doar dupa o citire din definitia listei).
Private Function NumeLista(ByVal nr As Long) As String
    Dim p As Variant
    Dim titlu As String

    p = Split(mInfoListe, vbLf)
    If nr - 1 <= UBound(p) Then titlu = Trim$(Split(CStr(p(nr - 1)) & "|", "|")(0))
    NumeLista = "Lista " & nr & IIf(Len(titlu) > 0, " (" & titlu & ")", "")
End Function

Private Function EtichetaMeniuLista(ByVal nr As Long) As String
    Dim p As Variant
    Dim cate As String
    Dim activa As Boolean

    activa = BrowserLogica.ListaSentryActiva(Setari.CfgOptional("SentryListeOprite", ""), nr)
    p = Split(mInfoListe, vbLf)
    If nr - 1 <= UBound(p) Then cate = Trim$(Split(CStr(p(nr - 1)) & "||", "|")(1))
    EtichetaMeniuLista = IIf(activa, ChrW(10003) & " ", ChrW(10007) & " ") & NumeLista(nr) & _
                         IIf(Len(cate) > 0, ", " & cate & " tichete", "") & _
                         IIf(activa, " (clic = o opresc)", " (oprita; clic = o pornesc)")
End Function

' Porneste; pe pauza reia; pornit opreste (meniul butonului si meniul Unelte).
Public Sub Comuta()
    If mActiv And mPauza Then
        Reia
    ElseIf mActiv Then
        Opreste "butonul SENTRY MODE"
    Else
        Porneste
    End If
End Sub

Public Sub Porneste()
    Dim n As Long

    If mActiv Then Exit Sub
    If Flux.InRulare Then
        MsgBox "Robotul ruleaza acum. SENTRY MODE porneste cand robotul sta.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    If Not EditorPasi.ModTichete() Then
        MsgBox "SENTRY MODE merge doar pe tichete: alege in Panou Process tickets mode.", vbInformation, "Robot SAP - SENTRY MODE"
        Exit Sub
    End If
    n = NumarLinii(BrowserLogica.LinkuriSentry(Liste()))
    If n = 0 Then
        MsgBox "Completeaza in Config (sectiunea TICHETE) SentryListe = link-urile listelor tale din ServiceNow " & _
               "(sau ServiceNowUrl).", vbExclamation, "Robot SAP - SENTRY MODE"
        Exit Sub
    End If
    mActiv = True
    mPauza = False
    mInCiclu = False
    mLegatura = ""
    mEroareListe = ""
    mClasificate = ""
    mSarite = ""
    mAsteptare = ""
    mRezumat = ""
    mCautari = 0
    mProcesate = 0
    mProblemeLaRand = 0
    mUltimaVerificare = 0
    mUltimaCautare = 0
    mAmanatPana = 0
    mUltimulSemn = Now
    mPregatite = ""
    mAnuntate = ""
    Set mOcrPornit = Nothing
    Tichete.UitaToatePregatirile                  ' v4.04: formularele pregatite la o pornire de dinainte
    Jurnal.Scrie PAS_JURNAL, "START: verific legatura cu ServiceNow la fiecare minut si citesc " & n & _
                 IIf(n = 1, " lista", " liste") & " la " & MINUTE_CAUTARE & " minute" & _
                 IIf(Len(Trim$(Setari.CfgOptional("SentryListeOprite", ""))) > 0, " (oprite de tine: " & _
                     Setari.CfgOptional("SentryListeOprite", "") & ")", "") & ". " & TextMod() & TextPregatire()
    Interfata.Stare "SENTRY MODE pornit: prima verificare acum."
    RedaButon
    Programeaza 1
End Sub

Public Sub Opreste(Optional ByVal motiv As String = "")
    Dim m As String

    If Not mActiv Then Exit Sub
    m = motiv
    mActiv = False
    mPauza = False
    AnuleazaProgramarea
    Jurnal.Scrie PAS_JURNAL, "STOP" & IIf(Len(m) > 0, " (" & m & ")", "") & ": " & mCautari & " cautari, " & mProcesate & _
                 " tichete pornite" & IIf(Len(mRezumat) > 0, "; ultima cautare: " & mRezumat, "")
    Interfata.Stare "SENTRY MODE oprit."
    RedaButon
End Sub

' La inchiderea registrului: fara Log (registrul nu se mai modifica); un OnTime ramas ar redeschide fisierul.
Public Sub OpresteLaInchidere()
    mActiv = False
    mPauza = False
    AnuleazaProgramarea
End Sub

Private Sub Pauza(ByVal motiv As String)
    mPauza = True
    Jurnal.Scrie PAS_JURNAL, "PAUZA: " & motiv & ". Verific in continuare legatura si listele, dar nu pornesc tichete. " & _
                 "Apasa butonul SENTRY ca sa reiei."
    Interfata.Stare "SENTRY pe pauza: " & Left$(motiv, 150)
    RedaButon
    ' v4.01: Excel clipeste si (Config NotificareMail) un mail catre tine: Sentry ruleaza nesupravegheat
    Notificari.Anunta "Robot SAP: SENTRY MODE pe pauza", "SENTRY MODE a pus pauza: " & motiv & "." & vbCrLf & vbCrLf & _
                      "Verific in continuare legatura si listele, dar nu mai pornesc tichete pana apesi butonul SENTRY " & _
                      "(Reia SENTRY MODE)." & IIf(Len(mRezumat) > 0, vbCrLf & vbCrLf & "Ultima cautare: " & mRezumat, "") & _
                      vbCrLf & "Ora: " & Format$(Now, "dd.mm.yyyy hh:nn")
End Sub

Private Sub Reia()
    mPauza = False
    mProblemeLaRand = 0
    mAmanatPana = 0
    mAsteptare = ""
    Jurnal.Scrie PAS_JURNAL, "reiau (din pauza)"
    Interfata.Stare "SENTRY MODE reluat."
    RedaButon
    Programeaza 1
End Sub

' ---------------------------------------------------------------------
'  Ciclul: Application.OnTime la fiecare minut, doar cand robotul sta
' ---------------------------------------------------------------------
Public Sub Tic()
    Dim motiv As String
    Dim lucrat As Boolean, pregatit As Boolean

    mUrmatoarea = 0
    If Not mActiv Then Exit Sub
    If mInCiclu Or Flux.InRulare Then
        Programeaza SECUNDE_VERIFICARE
        Exit Sub
    End If
    mInCiclu = True
    On Error GoTo Eroare
    VerificaLegatura
    If mLegatura = "OK" Then
        If mCautari = 0 Or (Now - mUltimaCautare) * 1440 >= MINUTE_CAUTARE - 0.05 Then Cauta
        If Len(mEroareListe) = 0 And mCautari > 0 Then lucrat = IncearcaUnTichet()
        If Len(mEroareListe) = 0 And mCautari > 0 And Not lucrat Then pregatit = Pregateste()     ' v4.04
    End If
    If (Now - mUltimulSemn) * 1440 >= MINUTE_SEMN Then
        mUltimulSemn = Now
        Jurnal.Scrie PAS_JURNAL, "inca activ" & IIf(mPauza, " (pe pauza)", "") & ": legatura " & _
                     IIf(mLegatura = "OK", "OK", "NU merge") & "; " & IIf(Len(mRezumat) > 0, mRezumat, "listele inca necitite") & _
                     IIf(Len(mAsteptare) > 0, "; astept: " & mAsteptare, "") & _
                     IIf(Len(mPregatite) > 0, "; " & BrowserLogica.RezumatPregatiteSentry(mPregatite), "")
    End If
Gata:
    mInCiclu = False
    On Error Resume Next
    RedaButon
    If mActiv Then Programeaza IIf(lucrat Or pregatit, SECUNDE_DUPA_TICHET, SECUNDE_VERIFICARE)
    Exit Sub
Eroare:
    motiv = Err.Description                       ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Jurnal.Scrie PAS_JURNAL, "eroare neasteptata (Sentry continua): " & motiv
    Resume Gata
End Sub

' Edge-ul robotului, driverul, sesiunea si logarea (Browser.Porneste le reface daca lipsesc). In Log doar schimbarile.
Private Sub VerificaLegatura()
    Dim inainte As String, motiv As String

    inainte = mLegatura
    On Error Resume Next
    Browser.Porneste
    If Err.Number <> 0 Then motiv = Err.Description
    Err.Clear
    On Error GoTo 0
    If Len(motiv) = 0 Then
        mLegatura = "OK"
    Else
        mLegatura = Left$(Replace(Replace(motiv, vbCr, " "), vbLf, " "), 300)
    End If
    mUltimaVerificare = Now
    If mLegatura = inainte Then Exit Sub
    If mLegatura = "OK" Then
        Jurnal.Scrie PAS_JURNAL, IIf(Len(inainte) = 0, "legatura cu ServiceNow: OK", "legatura cu ServiceNow a revenit")
    Else
        Jurnal.Scrie PAS_JURNAL, "legatura cu ServiceNow NU merge (reincerc la fiecare minut): " & mLegatura
    End If
End Sub

' Listele -> tichetele clasificate; in Log doar tichetele noi, cele reluate si schimbarile de stare ale citirii.
Private Sub Cauta()
    Dim raport As String, eroare As String, clas As String, noi As String, inainte As String, reluate As String

    clas = CitesteListele(raport, eroare)
    mCautari = mCautari + 1
    mUltimaCautare = Now
    If eroare <> mEroareListe Then
        If Len(eroare) > 0 Then
            Jurnal.Scrie PAS_JURNAL, "citirea listelor: " & eroare
        Else
            Jurnal.Scrie PAS_JURNAL, "citirea listelor merge din nou"
        End If
    End If
    mEroareListe = eroare
    If Len(eroare) > 0 Then Exit Sub              ' o lista necitita ar face tichetele ei "noi" la urmatoarea cautare
    noi = BrowserLogica.NoiSentry(clas, mClasificate)
    mClasificate = clas
    mRezumat = BrowserLogica.RezumatSentry(clas)
    If mCautari = 1 Or Len(noi) > 0 Then
        Jurnal.Scrie PAS_JURNAL, IIf(mCautari = 1, "prima cautare: ", "s-au schimbat listele: ") & mRezumat
    End If
    If Len(noi) > 0 Then Jurnal.Scrie PAS_JURNAL, TextNoi(noi)
    inainte = mSarite
    mSarite = BrowserLogica.SariteDupaCautare(mSarite, clas)
    reluate = BrowserLogica.NumereScoaseSentry(inainte, mSarite)
    If Len(reluate) > 0 Then Jurnal.Scrie PAS_JURNAL, "s-au schimbat in ServiceNow dupa ce le-am incercat, le reiau: " & reluate
    ' v4.04: pregatirile tichetelor iesite din liste sau schimbate in ServiceNow (se pregatesc din nou)
    inainte = mPregatite
    mPregatite = BrowserLogica.CuratePregatiteSentry(mPregatite, clas)
    UitaPregatiri BrowserLogica.ScoasePregatiteSentry(inainte, mPregatite)
End Sub

' "noi in liste: AFC1 de procesat, AFC2 nealocat, ..." si ce face Sentry cu ele.
Private Function TextNoi(ByVal noi As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim s As String

    p = Split(noi, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        If Len(s) > 0 Then s = s & ", "
        s = s & f(1) & " " & BrowserLogica.EtichetaCategorieSentry(CStr(f(0)))
    Next i
    If Setari.CfgBoolOptional("DryRun", True) Then
        TextNoi = "noi in liste: " & s & ". Mod Test: doar citesc (Sentry le proceseaza in modul Real)."
    Else
        TextNoi = "noi in liste: " & s & ". Le iau pe rand, cel mai vechi primul; pe cele redeschise le verifici de mana."
    End If
End Function

' ---------------------------------------------------------------------
'  v3.81: un tichet din coada, cu toate regulile. True = a pornit robotul.
' ---------------------------------------------------------------------
Private Function IncearcaUnTichet() As Boolean
    Dim linie As String, numar As String, sysId As String, cat As String, stare As String, r As String, motiv As String
    Dim problema As String
    Dim f As Variant
    Dim raspuns As Long
    Dim acceptaNou As Boolean

    If mPauza Then Exit Function
    If Setari.CfgBoolOptional("DryRun", True) Then
        Asteapta "mod Test: Sentry doar citeste (trece Panoul pe Real ca sa proceseze tichetele)"
        Exit Function
    End If
    linie = BrowserLogica.PrimulDinCoadaSentry(mClasificate, mSarite)
    ' v4.04: un tichet la care pregatirea din timp a gasit o problema nu se ia (nici Assign to me), pana se schimba
    Do While Len(linie) > 0
        problema = BrowserLogica.ProblemaPregatireSentry(mPregatite, linie)
        If Len(problema) = 0 Then Exit Do
        numar = CStr(Split(linie & "||", "|")(1))
        mSarite = BrowserLogica.AdaugaSaritSentry(mSarite, numar)
        Jurnal.Scrie PAS_JURNAL, "nu iau tichetul " & numar & ": la pregatirea din timp am gasit o problema (" & problema & _
                     "). Il reiau cand se schimba in ServiceNow; il poti face de mana."
        linie = BrowserLogica.PrimulDinCoadaSentry(mClasificate, mSarite)
    Loop
    If Len(linie) = 0 Then
        Asteapta ""
        Exit Function
    End If
    If Now < mAmanatPana Then Exit Function
    If Interfata.OprireNeterminata() Then
        Asteapta "robotul e oprit la un tichet (Continua de la pasul / Continua lista): termina-l sau apasa OPRESTE"
        Exit Function
    End If
    If EcranBlocat() Then
        Asteapta "ecranul e blocat sau e pornit screensaver-ul: tastele nu ajung in SAP"
        Exit Function
    End If
    If SecundeInactiv() < InactivMin() * 60 Then
        Asteapta "lucrezi la calculator: incep un tichet dupa " & InactivMin() & " minute fara mouse si tastatura"
        Exit Function
    End If
    Asteapta ""
    f = Split(linie & "|||||", "|")
    cat = CStr(f(0))
    numar = CStr(f(1))
    sysId = CStr(f(2))

    raspuns = Tichete.IntrebareCuTimp(BrowserLogica.TextAnuntSentry(numar, cat, AnuntSec(), MINUTE_AMANARE), TITLU_ANUNT, AnuntSec())
    If raspuns = vbNo Then
        mAmanatPana = Now + TimeSerial(0, MINUTE_AMANARE, 0)
        Jurnal.Scrie PAS_JURNAL, "ai amanat tichetul " & numar & ": nu pornesc nimic " & MINUTE_AMANARE & " minute"
        Exit Function
    End If
    ' o singura incercare pe tichet, pana se schimba in ServiceNow (SariteDupaCautare)
    mSarite = BrowserLogica.AdaugaSaritSentry(mSarite, numar)
    mUltimaCautare = 0                            ' dupa tichet: listele din nou, imediat
    IncearcaUnTichet = True
    Jurnal.Scrie PAS_JURNAL, "incep tichetul " & numar & " (" & BrowserLogica.EtichetaCategorieSentry(cat) & ")" & _
                 IIf(raspuns = vbYes, ", confirmat de tine", ", fara raspuns in " & AnuntSec() & " s")
    acceptaNou = (cat = BrowserLogica.SENTRY_NOU_AL_TAU)
    If BrowserLogica.CategorieCereAssign(cat) Then
        On Error Resume Next
        stare = Tichete.AssignToMe(numar, sysId)
        If Err.Number <> 0 Then motiv = Err.Description
        Err.Clear
        On Error GoTo 0
        If Len(motiv) > 0 Then
            Jurnal.Scrie PAS_JURNAL, "Assign to me nu a mers la " & numar & ", il sar: " & motiv
            NumaraProblema numar & ": " & motiv
            Exit Function
        End If
        acceptaNou = (stare = BrowserLogica.STARE_NEW)
    End If
    r = Interfata.PornesteDinSentry(numar, acceptaNou)
    mProcesate = mProcesate + 1
    Jurnal.Scrie PAS_JURNAL, "tichetul " & numar & ": " & r
    If Left$(r, 8) = "REZOLVAT" Or Left$(r, 8) = "APROBARE" Then
        mProblemeLaRand = 0
    ElseIf Left$(r, 5) = "OPRIT" Then
        Pauza "rularea s-a oprit la " & numar & " (" & Mid$(r, 8) & ")"
    Else
        NumaraProblema numar & ": " & r
    End If
End Function

Private Sub NumaraProblema(ByVal motiv As String)
    mProblemeLaRand = mProblemeLaRand + 1
    If mProblemeLaRand >= MAX_PROBLEME_LA_RAND Then
        Pauza MAX_PROBLEME_LA_RAND & " tichete la rand cu probleme (ultimul: " & Left$(motiv, 200) & ")"
    End If
End Sub

' De ce nu incepe acum un tichet; in Log doar cand se schimba ("" = nimic de asteptat).
Private Sub Asteapta(ByVal motiv As String)
    If motiv = mAsteptare Then Exit Sub
    mAsteptare = motiv
    If Len(motiv) > 0 Then Jurnal.Scrie PAS_JURNAL, "astept: " & motiv
End Sub

' Ecranul e blocat (sau ruleaza screensaver-ul)? Atunci tastele nu ajung in SAP.
Private Function EcranBlocat() As Boolean
    Dim h As LongPtr
    Dim ruleaza As Long

    On Error GoTo Gata
    h = SentryOpenInputDesktop(0, 0, DESKTOP_SWITCHDESKTOP)
    If h = 0 Then
        EcranBlocat = True
        Exit Function
    End If
    EcranBlocat = (SentrySwitchDesktop(h) = 0)
    SentryCloseDesktop h
    If Not EcranBlocat Then
        If SentryParametri(SPI_GETSCREENSAVERRUNNING, 0, ruleaza, 0) <> 0 Then EcranBlocat = (ruleaza <> 0)
    End If
Gata:
End Function

' De cate secunde nu ai atins mouse-ul sau tastatura (0 daca Windows nu spune).
Private Function SecundeInactiv() As Double
    Dim li As LASTINPUTINFO

    On Error GoTo Gata
    li.cbSize = 8
    If SentryUltimaAtingere(li) = 0 Then Exit Function
    SecundeInactiv = BrowserLogica.InactivSecunde(CDbl(SentryTick()), CDbl(li.dwTime))
Gata:
End Function

Private Function InactivMin() As Long
    InactivMin = CLng(Val(Setari.CfgOptional("SentryInactivMin", "2")))
    If InactivMin < 0 Then InactivMin = 0
    If InactivMin > 120 Then InactivMin = 120
End Function

Private Function AnuntSec() As Long
    AnuntSec = CLng(Val(Setari.CfgOptional("SentryAnuntSec", "15")))
    If AnuntSec < 5 Then AnuntSec = 5
    If AnuntSec > 300 Then AnuntSec = 300
End Function

Private Function TextMod() As String
    If Setari.CfgBoolOptional("DryRun", True) Then
        TextMod = "Mod Test: doar citesc, nu procesez si nu aloc nimic."
    Else
        TextMod = "Mod Real: iau tichetele tale Open si pe cele nealocate (Assign to me), unul cate unul, cu ecranul " & _
                  "deblocat, dupa " & InactivMin() & " minute fara mouse si tastatura si cu anunt de " & AnuntSec() & " s. " & _
                  "Tichetele altora nu le ating."
    End If
End Function

' Listele din SentryListe: tichetele celor pornite (BrowserLogica.ClasificaSentry, fara dubluri). toate = si cele oprite
' de tine, doar pentru raport (Diagnostic): tichetele lor nu intra. raport = un rand pe lista; eroare = problemele, cu "; "
' (o lista care nu merge nu le opreste pe celelalte). mInfoListe = titlul si numarul de tichete al fiecarei liste (meniul).
Private Function CitesteListele(ByRef raport As String, ByRef eroare As String, Optional ByVal toate As Boolean = False) As String
    Dim linkuri As Variant
    Dim i As Long
    Dim link As String, listId As String, filtru As String, sursa As String, eticheta As String
    Dim r As String, randuri As String, motiv As String, oprite As String, titlu As String, cate As String, info As String
    Dim p() As String
    Dim activa As Boolean, citesc As Boolean

    raport = ""
    eroare = ""
    citesc = toate
    oprite = Setari.CfgOptional("SentryListeOprite", "")
    linkuri = Split(BrowserLogica.LinkuriSentry(Liste()), vbLf)
    For i = LBound(linkuri) To UBound(linkuri)
        link = CStr(linkuri(i))
        listId = BrowserLogica.ListIdDinLink(link)
        eticheta = "Lista " & (i + 1) & IIf(Len(listId) > 0, " (" & Left$(listId, 8) & "...)", "")
        activa = BrowserLogica.ListaSentryActiva(oprite, i + 1)
        titlu = TitluAnterior(i + 1)
        cate = ""
        motiv = ""
        filtru = BrowserLogica.FiltruDinLink(link)
        sursa = "din link"
        On Error GoTo EroareLista
        If Not activa And Not citesc Then
            raport = raport & eticheta & ": oprita de tine (nu o citesc si nu iau tichete din ea)" & vbCrLf
        Else
            If Len(filtru) = 0 Then
                If Len(listId) = 0 Then Err.Raise ERR_CONFIG, "Sentry", "link fara list-id si fara filtru"
                r = Rezultat(BrowserLogica.ScriptDefinitieLista(listId), 60)
                p = Split(r & String$(7, vbTab), vbTab)
                If p(0) <> "OK" Then
                    Err.Raise ERR_CONFIG, "Sentry", "nu pot citi filtrul listei (" & p(1) & "). Deschide lista in ServiceNow, " & _
                              "pune un filtru (de ex. pe State) si copiaza in SentryListe link-ul care are __state__"
                End If
                If StrComp(Trim$(p(2)), Tichete.Tabel(), vbTextCompare) <> 0 Then
                    Err.Raise ERR_CONFIG, "Sentry", "lista e pe tabelul '" & p(2) & "', nu pe tichete (" & Tichete.Tabel() & ")"
                End If
                filtru = BrowserLogica.FiltruSigur(p(3))
                If Len(filtru) = 0 Then Err.Raise ERR_CONFIG, "Sentry", "lista nu are filtru: nu citesc tot tabelul tichetelor"
                sursa = "din definitia listei (" & p(1) & ", '" & p(4) & "')"
                If Len(Trim$(p(4))) > 0 Then titlu = Trim$(p(4))
            End If
            r = Rezultat(BrowserLogica.ScriptTicheteSentry(Tichete.Tabel(), filtru), 120)
            p = Split(r & vbTab & vbTab, vbTab)
            If p(0) <> "OK" Then Err.Raise ERR_CONFIG, "Sentry", "raspuns neasteptat la tichete (" & Left$(r, 80) & ")"
            cate = p(1)
            If UBound(p) > 4 And activa Then
                If Len(randuri) > 0 Then randuri = randuri & vbTab
                randuri = randuri & Join(Felie(p, 3), vbTab)
            End If
            raport = raport & eticheta & IIf(activa, "", " [OPRITA de tine: Sentry nu o foloseste]") & ": filtrul " & sursa & _
                     ": " & Left$(filtru, 300) & IIf(Len(filtru) > 300, "...", "") & vbCrLf & "    " & p(1) & _
                     IIf(p(1) = "1", " tichet", " tichete") & IIf(p(2) = "DA", " (doar primele; lista e mai lunga)", "") & vbCrLf
        End If
UrmLista:
        On Error GoTo 0
        If i > LBound(linkuri) Then info = info & vbLf
        info = info & Replace(titlu, "|", " ") & "|" & cate
    Next i
    mInfoListe = info
    CitesteListele = BrowserLogica.ClasificaSentry(randuri)
    Exit Function
EroareLista:
    motiv = Err.Description
    If Len(eroare) > 0 Then eroare = eroare & "; "
    eroare = eroare & eticheta & ": " & motiv
    raport = raport & eticheta & ": NU merge: " & motiv & vbCrLf
    Resume UrmLista
End Function

' Titlul listei nr de la citirea de dinainte ("" daca nu-l stiu).
Private Function TitluAnterior(ByVal nr As Long) As String
    Dim p As Variant

    If Len(mInfoListe) = 0 Then Exit Function
    p = Split(mInfoListe, vbLf)
    If nr - 1 <= UBound(p) Then TitluAnterior = Trim$(Split(CStr(p(nr - 1)) & "|", "|")(0))
End Function

' Elementele de la k incolo, fara cele goale.
Private Function Felie(ByRef p() As String, ByVal k As Long) As Variant
    Dim r() As String
    Dim i As Long, n As Long

    ReDim r(0 To UBound(p) - k)
    For i = k To UBound(p)
        If Len(p(i)) > 0 Then
            r(n) = p(i)
            n = n + 1
        End If
    Next i
    If n = 0 Then
        Felie = Array()
    Else
        ReDim Preserve r(0 To n - 1)
        Felie = r
    End If
End Function

' Config SentryListe; gol = lista din ServiceNowUrl.
Private Function Liste() As String
    Dim s As String

    s = Setari.CfgOptional("SentryListe", "")
    If Len(BrowserLogica.LinkuriSentry(s)) = 0 Then s = Setari.CfgOptional("ServiceNowUrl", "")
    Liste = s
End Function

' ---------------------------------------------------------------------
'  v4.04: pregatirea din timp a tichetelor din coada (doar citire)
' ---------------------------------------------------------------------
' Cel mult Config SentryPregatite tichete din capul cozii, unul pe verificare, cand robotul sta, nu e oprit la un tichet si
' nu ai atins mouse-ul sau tastatura de SECUNDE_INACTIV_PREGATIRE secunde. True = a pregatit unul (urmatorul peste 5 s).
Private Function Pregateste() As Boolean
    Dim n As Long
    Dim linie As String

    If mPauza Then Exit Function
    n = BrowserLogica.NrPregatiteSentry(Setari.CfgOptional("SentryPregatite", ""))
    If n = 0 Then Exit Function
    If Interfata.OprireNeterminata() Then Exit Function
    If SecundeInactiv() < SECUNDE_INACTIV_PREGATIRE Then Exit Function
    VerificaOcrPregatite
    linie = BrowserLogica.DePregatitSentry(mClasificate, mSarite, mPregatite, n)
    If Len(linie) = 0 Then Exit Function
    PregatesteTichet linie
    Pregateste = True
End Function

' Un tichet: starea si numerele din ServiceNow, formularul in Downloads\RobotSAP-pregatite, recunoasterea lui (Excel) sau
' OCR-ul in fundal (PDF scanat), credit note si aprobarea EP1. Nu scrie nimic in ServiceNow si nu atinge SAP. O eroare
' (legatura, pagina) nu e o problema a tichetului: robotul il face ca de obicei.
Private Sub PregatesteTichet(ByVal linie As String)
    Dim f As Variant
    Dim numar As String, actualizat As String, sysId As String, nr As String, atasament As String
    Dim cale As String, numere As String, info As String, problema As String, motiv As String

    f = Split(linie & "|||||", "|")
    numar = CStr(f(1))
    actualizat = CStr(f(5))
    Interfata.Stare "SENTRY: pregatesc din timp tichetul " & numar & " (doar citire)..."
    On Error GoTo Esec
    If Not Tichete.TichetDupaNumar(numar, sysId, nr, atasament) Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_EROARE, "", "nu l-am gasit in ServiceNow"
        Exit Sub
    End If
    If BrowserLogica.TichetRedeschis(Tichete.UltimaStareCod(), Tichete.UltimaRezolvare()) Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, BrowserLogica.MESAJ_REDESCHIS
        Exit Sub
    End If
    numere = Tichete.NumereDejaPeTichet(sysId)
    If Len(numere) > 0 Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, BrowserLogica.MesajNumerePeTichet(numar, numere)
        Exit Sub
    End If
    If Len(atasament) = 0 Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, "", "nu are Primary Attachment (formularul)"
        Exit Sub
    End If
    cale = Tichete.DescarcaInPregatire(atasament, numar)
    If StrComp(Right$(cale, 4), ".pdf", vbTextCompare) = 0 Then
        ' Invoice Request Form scanat (JosefE_EP1, EP1): OCR-ul merge in fundal; rezultatul il vede o verificare urmatoare
        info = InfoEp1(sysId, problema)
        If Len(problema) > 0 Then
            NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, problema
        ElseIf Binder.PornesteOcrInFundal(cale, Tichete.DosarPregatire(atasament, numar) & "\" & Tichete.OCR_PREGATIT) Then
            If mOcrPornit Is Nothing Then Set mOcrPornit = CreateObject("Scripting.Dictionary")
            mOcrPornit(UCase$(numar)) = Now
            NoteazaPregatire numar, actualizat, BrowserLogica.PREG_OCR, atasament, info
        Else
            NoteazaPregatire numar, actualizat, BrowserLogica.PREG_GATA, atasament, _
                             "PDF scanat descarcat; OCR-ul il face robotul (Tesseract inca nu e gata)" & info
        End If
        Exit Sub
    End If
    RecunoastePregatit numar, actualizat, sysId, atasament, cale
    Exit Sub
Esec:
    motiv = Err.Description
    Resume Necitit
Necitit:
    On Error Resume Next                          ' fara bucla: o eroare aici nu se mai intoarce in Esec
    NoteazaPregatire numar, actualizat, BrowserLogica.PREG_EROARE, atasament, motiv
End Sub

' Formularul Excel pregatit: recunoscut ca la rulare (registrul la care lucrezi ramane activ) si verificat ca in
' Flux.FormularDescarcat (formular invatat, sistem, JackR / Contracts Team, credit note si aprobarea EP1).
Private Sub RecunoastePregatit(ByVal numar As String, ByVal actualizat As String, ByVal sysId As String, _
                               ByVal atasament As String, ByVal cale As String)
    Dim st As String, sistem As String, problema As String, info As String, motiv As String

    st = Sabloane.RecunoasteInFundal(cale)
    If st = SablonLogica.REC_NU Then
        motiv = Sabloane.MotivNerecunoscut()
        If InStr(1, motiv, "nu am putut citi", vbTextCompare) = 1 Then
            NoteazaPregatire numar, actualizat, BrowserLogica.PREG_EROARE, atasament, motiv
        Else
            NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, "formular nerecunoscut: " & motiv
        End If
        Exit Sub
    End If
    If st = SablonLogica.REC_VARIANTA And Not Sabloane.VariantaMassUpload() Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, Sabloane.MesajVarianta()
        Exit Sub
    End If
    sistem = Sabloane.SistemCurent()
    If Len(sistem) = 0 Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, "formularul " & Sabloane.SablonCurent() & _
                         " nu are inca pasi SAP (foaia Sabloane, coloana Sistem)"
        Exit Sub
    End If
    problema = Sabloane.ProblemaJackR()
    If Len(problema) = 0 And StrComp(sistem, Binder.SISTEM_SPARES, vbTextCompare) = 0 Then info = InfoEp1(sysId, problema)
    If Len(problema) > 0 Then
        NoteazaPregatire numar, actualizat, BrowserLogica.PREG_PROBLEMA, atasament, problema
        Exit Sub
    End If
    NoteazaPregatire numar, actualizat, BrowserLogica.PREG_GATA, atasament, Sabloane.SablonCurent() & " -> " & sistem & info
End Sub

' EP1, ca la rulare (doar citire): credit note (F-27 inca neinvatat) si aprobarea ServiceNow pentru Internal User-ii din
' Config AprobareInternalUser. Intoarce "; aprobarea ServiceNow: ..." sau ""; problema = de ce robotul s-ar opri.
Private Function InfoEp1(ByVal sysId As String, ByRef problema As String) As String
    Dim stare As String, detalii As String

    problema = ""
    If Tichete.EsteCreditNote(sysId) Then
        problema = "credit note pe EP1: F-27 nu e inca invatat, il faci de mana"
        Exit Function
    End If
    If Not BrowserLogica.InternalUserPotrivit(Tichete.UltimulInternalUser(), _
                                              Setari.CfgPentruProfil("AprobareInternalUser", Binder.SISTEM_SPARES, "")) Then
        Exit Function
    End If
    stare = Tichete.StareAprobare(sysId, detalii)
    Select Case stare
        Case BrowserLogica.APROBARE_APROBAT
            InfoEp1 = "; aprobarea ServiceNow: aprobat"
        Case BrowserLogica.APROBARE_ASTEPTARE
            InfoEp1 = "; aprobarea ServiceNow: in asteptare (robotul il sare pana e aprobat)"
        Case BrowserLogica.APROBARE_NETRIMIS
            InfoEp1 = "; aprobarea ServiceNow: netrimisa (robotul o cere, fara SAP)"
        Case BrowserLogica.APROBARE_RESPINS
            problema = "aprobarea ServiceNow a fost respinsa (" & detalii & ")"
        Case Else
            InfoEp1 = "; aprobarea ServiceNow: neclara acum (robotul o verifica din nou)"
    End Select
End Function

' OCR-urile pornite in fundal: rezultatul gata -> gata (sau problema); fara rezultat dupa MINUTE_OCR_PREGATIRE minute
' -> il face robotul.
Private Sub VerificaOcrPregatite()
    Dim lista As Variant, f As Variant
    Dim i As Long
    Dim numar As String, rez As String, pornit As Date

    lista = Split(BrowserLogica.PregatiteCuStarea(mPregatite, BrowserLogica.PREG_OCR), vbLf)
    For i = LBound(lista) To UBound(lista)
        numar = CStr(lista(i))
        If Len(numar) > 0 Then
            f = Split(BrowserLogica.PregatireSentry(mPregatite, numar) & "|||", "|")   ' actualizat|stare|atasament|text
            rez = Binder.OcrPregatit(Tichete.DosarPregatire(CStr(f(2)), numar) & "\" & Tichete.OCR_PREGATIT)
            If mOcrPornit Is Nothing Then Set mOcrPornit = CreateObject("Scripting.Dictionary")
            If Not mOcrPornit.Exists(UCase$(numar)) Then mOcrPornit(UCase$(numar)) = Now
            pornit = mOcrPornit(UCase$(numar))
            If Left$(rez, 3) = "OK" & vbTab Then
                If UBound(Split(Mid$(rez, 4), vbTab)) = 8 Then
                    NoteazaPregatire numar, CStr(f(0)), BrowserLogica.PREG_GATA, CStr(f(2)), "formular scanat (PDF) citit cu OCR: " & _
                                     Binder.SABLON_CERERE_PDF & " -> " & Binder.SISTEM_SPARES & CStr(f(3))
                Else
                    NoteazaPregatire numar, CStr(f(0)), BrowserLogica.PREG_PROBLEMA, CStr(f(2)), _
                                     "OCR: numar incorect de campuri pe formularul scanat"
                End If
            ElseIf Len(rez) > 0 Then
                NoteazaPregatire numar, CStr(f(0)), BrowserLogica.PREG_EROARE, CStr(f(2)), "OCR in fundal: " & _
                                 Mid$(rez, InStr(rez & vbTab, vbTab) + 1) & " (robotul il incearca din nou)"
            ElseIf (Now - pornit) * 1440 >= MINUTE_OCR_PREGATIRE Then
                NoteazaPregatire numar, CStr(f(0)), BrowserLogica.PREG_EROARE, CStr(f(2)), "OCR-ul din fundal nu a terminat in " & _
                                 MINUTE_OCR_PREGATIRE & " minute (il face robotul)"
            End If
            If Left$(rez, 3) = "OK" & vbTab Or Len(rez) > 0 Or (Now - pornit) * 1440 >= MINUTE_OCR_PREGATIRE Then
                mOcrPornit.Remove UCase$(numar)
            End If
        End If
    Next i
End Sub

' Pregatirea in lista, in Log si pe Panou; o problema noua (tichet + sys_updated_on) se anunta o data: Excel clipeste si
' (Config NotificareMail) un mail catre tine.
Private Sub NoteazaPregatire(ByVal numar As String, ByVal actualizat As String, ByVal stare As String, _
                             ByVal atasament As String, ByVal text As String)
    Dim cheie As String

    mPregatite = BrowserLogica.PunePregatireSentry(mPregatite, numar, actualizat, stare, atasament, text)
    Jurnal.Scrie PAS_JURNAL, "pregatit din timp " & numar & ": " & BrowserLogica.EtichetaPregatireSentry(stare) & _
                 IIf(Len(text) > 0, " - " & text, "")
    Interfata.Stare "SENTRY: " & BrowserLogica.RezumatPregatiteSentry(mPregatite)
    If stare <> BrowserLogica.PREG_PROBLEMA Then Exit Sub
    cheie = UCase$(numar) & "|" & actualizat
    If InStr(1, vbLf & mAnuntate & vbLf, vbLf & cheie & vbLf, vbTextCompare) > 0 Then Exit Sub
    mAnuntate = mAnuntate & IIf(Len(mAnuntate) > 0, vbLf, "") & cheie
    Notificari.Anunta "Robot SAP: tichetul " & numar & " are o problema", _
                      "SENTRY MODE a pregatit din timp tichetul " & numar & " (doar citire) si a gasit o problema:" & vbCrLf & _
                      text & vbCrLf & vbCrLf & _
                      IIf(Setari.CfgBoolOptional("DryRun", True), "Mod Test: Sentry doar citeste.", _
                          "Robotul nu il ia (nici Assign to me) pana nu se schimba in ServiceNow; il poti face de mana.") & _
                      vbCrLf & "Ora: " & Format$(Now, "dd.mm.yyyy hh:nn")
End Sub

' Dosarele de pregatire ale tichetelor scoase din lista (numere despartite prin vbLf).
Private Sub UitaPregatiri(ByVal numere As String)
    Dim p As Variant
    Dim i As Long

    If Len(numere) = 0 Then Exit Sub
    p = Split(numere, vbLf)
    For i = LBound(p) To UBound(p)
        Tichete.UitaPregatirea CStr(p(i))
        If Not mOcrPornit Is Nothing Then
            If mOcrPornit.Exists(UCase$(CStr(p(i)))) Then mOcrPornit.Remove UCase$(CStr(p(i)))
        End If
    Next i
End Sub

' Pentru START si Diagnostic.
Private Function TextPregatire() As String
    Dim n As Long

    n = BrowserLogica.NrPregatiteSentry(Setari.CfgOptional("SentryPregatite", ""))
    If n = 0 Then
        TextPregatire = " Pregatirea din timp e oprita (Config SentryPregatite = 0)."
    Else
        TextPregatire = " Pregatesc din timp cel mult " & n & IIf(n = 1, " tichet", " tichete") & _
                        " din coada (doar citire), cand nu atingi mouse-ul si tastatura de " & SECUNDE_INACTIV_PREGATIRE & " s."
    End If
End Function

' Meniul SENTRY: ce a pregatit din timp, tichet cu tichet.
Public Sub ArataPregatite()
    Dim d As String

    d = BrowserLogica.DetaliiPregatiteSentry(mPregatite)
    If Len(d) = 0 Then d = "Niciun tichet pregatit inca."
    MsgBox "Tichetele pregatite din timp de SENTRY (doar citire):" & vbCrLf & vbCrLf & Left$(d, 1500) & vbCrLf & vbCrLf & _
           "Un tichet cu PROBLEMA nu il ia robotul (in Real) pana nu se schimba in ServiceNow. Formularele stau in " & _
           "Downloads\" & Tichete.DOSAR_PREGATITE & ".", vbInformation, TITLU_ANUNT
End Sub

' ---------------------------------------------------------------------
'  Diagnostic Sentry (meniul Unelte): doar citire. Ce filtru are fiecare
'  lista si de unde, cate tichete in fiecare categorie, ce ar face Sentry
'  acum (mod, ecran, inactivitate) si, daca exista un tichet nealocat,
'  butoanele de pe pagina lui (fara niciun clic). Raportul: Log si
'  Downloads.
' ---------------------------------------------------------------------
Public Sub Diagnostic()
    Dim raport As String, eroare As String, clas As String, pas As String, motiv As String, cale As String
    Dim lista As Variant, f As Variant, p As Variant
    Dim i As Long
    Dim primul As String, sysId As String, urmatorul As String

    If Flux.InRulare Or mInCiclu Then
        MsgBox "Robotul lucreaza acum. Diagnosticul Sentry merge cand robotul sta.", vbInformation, TITLU_DIAG
        Exit Sub
    End If
    On Error GoTo Esec
    Jurnal.Scrie "Diagnostic Sentry", "START (doar citire)"
    pas = "Edge-ul robotului si logarea in ServiceNow"
    Interfata.Stare "Diagnostic Sentry: " & pas & "..."
    Browser.Porneste
    pas = "listele din SentryListe"
    Interfata.Stare "Diagnostic Sentry: " & pas & "..."
    clas = CitesteListele(raport, eroare, True)
    urmatorul = BrowserLogica.PrimulDinCoadaSentry(clas, IIf(mActiv, mSarite, ""))
    raport = "DIAGNOSTIC SENTRY  (" & Format$(Now, "dd.mm.yyyy hh:nn") & ", tabel " & Tichete.Tabel() & ")" & vbCrLf & _
             "Doar citire: nu am scris nimic in ServiceNow si nu am apasat niciun buton." & vbCrLf & vbCrLf & _
             "LISTELE:" & vbCrLf & raport & vbCrLf & "TICHETELE: " & BrowserLogica.RezumatSentry(clas) & vbCrLf
    lista = Split(clas, vbLf)
    For i = LBound(lista) To UBound(lista)
        f = Split(CStr(lista(i)) & "|||||", "|")
        If BrowserLogica.CategorieInCoada(CStr(f(0))) Or CStr(f(0)) = BrowserLogica.SENTRY_REDESCHIS Then
            raport = raport & "  - " & f(1) & ": " & BrowserLogica.EtichetaCategorieSentry(CStr(f(0))) & _
                     " (state " & f(3) & ", deschis " & f(4) & ")" & vbCrLf
            If CStr(f(0)) = BrowserLogica.SENTRY_NEALOCAT And Len(primul) = 0 Then
                primul = CStr(f(1))
                sysId = CStr(f(2))
            End If
        End If
    Next i
    raport = raport & vbCrLf & "ACUM: " & TextMod() & vbCrLf & _
             "  - Sentry: " & IIf(mActiv, IIf(mPauza, "pe pauza", "pornit"), "oprit") & vbCrLf & _
             "  - ecran blocat: " & IIf(EcranBlocat(), "DA", "nu") & "; fara mouse si tastatura de " & _
             CLng(SecundeInactiv()) & " s (trebuie " & InactivMin() * 60 & " s)" & vbCrLf & _
             "  - urmatorul tichet: " & IIf(Len(urmatorul) > 0, Split(urmatorul & "||", "|")(1), "niciunul") & vbCrLf & _
             "  - pregatite din timp (v4.04): " & IIf(Len(mPregatite) > 0, vbCrLf & "      " & _
                 Replace(BrowserLogica.DetaliiPregatiteSentry(mPregatite), vbLf, vbCrLf & "      "), "niciunul" & _
                 TextPregatire()) & vbCrLf

    If Len(primul) > 0 Then
        pas = "pagina tichetului nealocat " & primul
        Interfata.Stare "Diagnostic Sentry: " & pas & "..."
        Tichete.ArataTichet sysId
        p = Split(Rezultat(BrowserLogica.ScriptDiagAprobarePagina(primul), 90) & String$(4, vbTab), vbTab)
        raport = raport & vbCrLf & "BUTOANELE PE TICHETUL NEALOCAT " & primul & " (pentru Assign to me; niciun clic):" & vbCrLf & _
                 "  " & Replace(Trim$(CStr(p(2))), " / ", vbCrLf & "  ") & vbCrLf
    Else
        raport = raport & vbCrLf & "Niciun tichet nealocat acum." & vbCrLf
    End If

    cale = Fisier.DosarDownloads() & "\RobotSAP-diagnostic-sentry.txt"
    Capturi.ScrieText cale, raport
    Jurnal.Scrie "Diagnostic Sentry", Left$(Replace(raport, vbCrLf, " | "), 4000)
    Interfata.StareFinala "Diagnostic Sentry: gata, raportul e in Downloads", True
    MsgBox Left$(raport, 1500) & IIf(Len(raport) > 1500, vbCrLf & "...", "") & vbCrLf & vbCrLf & _
           "Raportul complet: " & cale, IIf(Len(eroare) > 0, vbExclamation, vbInformation), TITLU_DIAG
    Exit Sub
Esec:
    motiv = Err.Description                       ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Jurnal.Scrie "Diagnostic Sentry", "oprit la " & pas & ": " & motiv
    Interfata.StareFinala "Diagnostic Sentry oprit la " & pas & ": " & motiv, False
    On Error GoTo 0
    MsgBox "Diagnosticul Sentry s-a oprit la " & pas & ":" & vbCrLf & motiv & vbCrLf & vbCrLf & _
           "Nu am scris nimic in ServiceNow.", vbExclamation, TITLU_DIAG
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
Private Sub Programeaza(ByVal secunde As Long)
    On Error Resume Next
    AnuleazaProgramarea
    mUrmatoarea = Now + TimeSerial(0, 0, secunde)
    Application.OnTime mUrmatoarea, "'" & ThisWorkbook.Name & "'!" & MACRO_TIC
End Sub

Private Sub AnuleazaProgramarea()
    On Error Resume Next
    If mUrmatoarea > 0 Then Application.OnTime mUrmatoarea, "'" & ThisWorkbook.Name & "'!" & MACRO_TIC, , False
    mUrmatoarea = 0
End Sub

Private Sub RedaButon()
    On Error Resume Next
    Pupitru.RedaSentry
End Sub

Private Function NumarLinii(ByVal s As String) As Long
    If Len(s) > 0 Then NumarLinii = UBound(Split(s, vbLf)) + 1
End Function

' Ruleaza scriptul (gol = date nevalide); "EROARE..." devine o eroare cu mesaj clar.
Private Function Rezultat(ByVal js As String, ByVal timeoutSec As Double) As String
    Dim r As String

    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Sentry", "date nevalide pentru scriptul din pagina (id sau filtru)"
    r = Browser.RuleazaScript(js, timeoutSec)
    If Left$(r, 6) = "EROARE" Then Err.Raise ERR_CONFIG, "Sentry", BrowserLogica.MesajEroareTichet(r)
    If Left$(r, 2) <> "OK" And Left$(r, 7) <> "NUGASIT" Then
        Err.Raise ERR_CONFIG, "Sentry", "Raspuns neasteptat din pagina ServiceNow: " & Left$(r, 120)
    End If
    Rezultat = r
End Function
