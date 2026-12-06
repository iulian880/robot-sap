Attribute VB_Name = "Flux"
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
'  Flux - ruleaza pasii sistemului activ, unul cate unul.
'
'  Foaia Pasi_<sistem> (un rand = un pas), vezi EditorPasi:
'    Nr | Activ | Bloc | Fereastra | Titlu contine | Actiune | Valoare |
'    Creeaza | Timeout sec | Observatii
'
'  Fereastra:  SAP   = ecran SAP (clasa din Config: SapClase)
'              POPUP = popup (clasa din Config: PopupClase)
'              WEB   = pagina din browser (clasa din Config: WebClase), de ex.
'                      tichetele; robotul aduce browserul in fata, iar la primul
'                      pas SAP de dupa el deschide/aduce SAP-ul
'              -     = fara fereastra (doar pentru PAUZA si EXPORT)
'
'  Actiune:    TASTE    - trimite secventa de taste din Valoare
'              TEXT     - lipeste textul din Valoare (Ctrl+V)
'              ASTEAPTA - doar asteapta fereastra
'              PAUZA    - asteapta numarul de milisecunde din Valoare
'              CLIPBOARD- pune textul din Valoare in clipboard, fara nicio tasta
'              EXPORT   - citeste exportul deschis de SAP in Excel
'                         Valoare = nume_fisier;coloana (litera sau numele din capul de tabel);COMENZI sau FACTURI
'              TASTE_DACA_APARE - tastele din Valoare, doar daca fereastra
'                         pasului apare in Timeout sec (implicit
'                         TimeoutPopupOptionalSec); altfel sare peste pas.
'                         Valoare goala = doar asteapta fereastra. Daca un
'                         POPUP optional nu apare, se sar si pasii imediat
'                         urmatori de pe acelasi popup (acelasi Titlu contine).
'              CITESTE  - Valoare = FACTURA sau COMANDA: Ctrl+C in campul in
'                         care SAP propune numarul (de ex. VF02 / VA03 dupa
'                         creare) si numarul ajunge in Rezultate.
'                         TICHET: numarul tichetului din titlul paginii (WEB).
'              ASTEAPTA_FISIER - asteapta fisierul descarcat in Downloads (de ex.
'                         formularul din tichet) si il ia ca fisier de intrare:
'                         il recunoaste si verifica valorile pasilor urmatori.
'              ASTEAPTA_LISTA - (Fereastra -) asteapta sa apara lista de istoric a SAP
'                         (TypeAheadPopup) de sub campul scris la pasul de dinainte, cel
'                         mult Valoare ms (implicit 1500); fara ea, tastele pasului urmator
'                         pot ajunge inaintea listei si SAP le ia ca pe un ENTER.
'              DACA     - conditie (Fereastra -): Valoare = de ex.
'                         {F:LZB-Kennzeichen (1)|PRIMUL}. Gol in formular = se sar
'                         pasii urmatori din acelasi Bloc (de ex. blocul SCB, doar
'                         la formularele care au SCB indicator).
'              FORMULAR_URMATOR - (Fereastra -, EP1, v3.85) tichet intercompany cu mai
'                         multe formulare: formularul urmator, rularea reia de la F-22.
'              VERIFICA - (Fereastra SAP / POPUP, v3.98) citeste campul in care e cursorul
'                         (Ctrl+A, Ctrl+C) si il compara cu Valoare (de ex. {F:Customer Number}).
'                         Litere pierdute: scrie din nou. SAP sarise in campul urmator: il
'                         gaseste in cel de dinainte. Alt camp: cu "|RELUARE:<bloc>" (de ex.
'                         {F:Customer Number}|RELUARE:F-22) iese din tranzactie (/n) si reia
'                         blocul o data, mai rar; altfel (sau a doua oara) se opreste inainte de ENTER.
'
'  Creeaza:    COMANDA sau FACTURA = pasul creeaza documente reale.
'              In DryRun robotul se opreste INAINTE de primul astfel de pas.
'
'  In Valoare se pot folosi:
'    {CALE_FISIER} {NUME_FISIER} {DOSAR_EXPORT} {AZI} {STAMP}
'    {COMENZI} {FACTURI}
'    {LUNA} (luna curenta, 2 cifre) {COD_TVA} {TEXT_SPARES} (EP1 Spares, v3.48)
'    {FACTURA} (ultima factura citita) {INTERCOMPANY} {FARA_INTERCOMPANY}
'    {BUSINESS_AREA} {FARA_BUSINESS_AREA} (EP1 Intercompany_EP1, v3.85)
'    {F:camp} {F:camp|forma}  valori din formularul de intrare (foaia Sabloane)
'
'  Sistemul SAP se alege dupa fisierul de intrare: un formular invatat (de ex.
'  PPT Manual, foaia Sabloane) merge cu pasii sistemului lui; un fisier care nu
'  e formular invatat, cu sistemul ai carui pasi nu scriu din formular (de ex.
'  S4, care incarca fisierul). Inainte de SAP se verifica si ca toate
'  campurile folosite de pasi au valori.
'  Process tickets mode (Panou): blocul Tichet (acelasi la toate sistemele)
'  deschide primul tichet si descarca formularul; abia atunci se stie sistemul,
'  iar rularea continua cu pasii lui, de dupa blocul Tichet.
'
'  Pasi la 5 s (butonul din Panou, pentru debugging): robotul face toti pasii,
'  dar asteapta DebugPauzaSec (5 s) inainte de fiecare, cu numaratoarea inversa
'  scrisa pe buton; click pe buton = pauza / continua. Inainte de pas aduce inapoi
'  in fata fereastra pasului (SAP, popup-ul SAP deschis sau browserul), daca
'  Excel a luat-o intre timp. Face si poze dupa fiecare pas, ca rularea cu poze.
'  Rulare cu poze (butonul din Panou): o poza a ecranului SAP dupa fiecare
'  pas si o arhiva .zip (poze + rulare.txt + Log + pasi), pentru verificare.
'  La o oprire pe o fereastra neasteptata, robotul ofera "Invata diferenta":
'  faci tu de mana bucata care lipseste si ea devine pasi (Inregistrare).
'
'  Pasii vin din foaia sistemului ales (Pasi_S4, Pasi_PT, ...),
'  vezi modulul EditorPasi. Se sar pasii cu Activ = NU si blocurile
'  debifate in Panou (BlocuriSarite din Config).
'  Fisierul de intrare vine din modulul Fisier.
'  Pasii se citesc o singura data intr-un tablou, nu celula cu celula.
' =====================================================================

Private mRuleaza As Boolean
Private mDupaLiniste As Boolean     ' pasul anterior a gasit ecranul SAP "linistit"
Private mDryRun As Boolean          ' modul Test: nu scriu nimic in Rezultate
Private mPasulCreeaza As Boolean    ' pasul curent creeaza documente: asezare intreaga inainte de taste
Private mPasAnteriorCreeaza As Boolean  ' pasul de dinainte a creat documente (comenzi, facturi)
Private mTipCreeazaPas As String       ' Creeaza al pasului curent (COMANDA / FACTURA / gol), v3.70
Private mTipCreeazaAnterior As String  ' Creeaza al pasului de dinainte: facturarea fara efect opreste
Private mSistem As String           ' sistemul rularii curente
Private mCale As String             ' fisierul de intrare al rularii curente
Private mComenzi As String
Private mFormularTichet As String
Private mFacturi As String
Private mCodTva As String          ' EP1: codul de TVA al rularii (A4/A0 intrebat o singura data)
Private mClientiComenzi As String   ' clientul (Sold-to) fiecarei comenzi din mComenzi, pentru ordinea facturilor
Private mStamp As String
Private mUltimeleTaste As String    ' tastele ultimului pas cu taste (CTRL+/ = urmeaza campul de comanda)
Private mCreate As String           ' ;COMANDA;FACTURA; - ce au creat pasii rularii
Private mCitite As String           ' ;COMANDA;FACTURA; - ce numere s-au citit (export sau CITESTE)
Private mListaIstoric As Long       ' de cate ori a fost lista de istoric a SAP in fata, in rulare
Private mPopupLipsa As String       ' popup-ul optional care nu a aparut: pasii urmatori de pe el se sar
Private mPornire As Date            ' cand a pornit rularea (fisierele descarcate dupa ea)
Private mDescarcare As Boolean      ' fisierul de intrare vine dintr-o descarcare (ASTEAPTA_FISIER)
Private mSapActivat As Boolean      ' SAP adus in fata; dupa pasi in browser se aduce din nou
Private mTichet As String           ' numarul tichetului (CITESTE TICHET)
Private mDeLa As Long              ' "Continua de la pasul" (v3.36): pasul de la care continua rularea; 0 = rulare normala
Private mCerereDeLa As Long
Private mFoaiePasi As Worksheet     ' foaia pasilor rularii (starea pasilor se coloreaza pe ea, v3.37)
Private mRandPas As Long            ' randul (in v) pasului in lucru; 0 = niciunul         ' cererea din Panou, preluata de RuleazaFlux
Private mTichetSysId As String      ' sys_id-ul tichetului deschis de TICHET_DESCHIDE (pentru TICHET_INCHIDE)
Private mTichetTitlu As String      ' titlul lui (dosarul binder-ului Spares, v3.47)
Private mModLista As Boolean        ' rulare automata pe o coada de tichete
Private mSentry As Boolean          ' v3.81: rularea vine din SENTRY MODE (un tichet ca lista, fara ferestre de raport)
Private mSentryAcceptNou As String  ' v3.81: tichetul luat de Sentry cu Assign to me: starea New nu cere confirmare
Private mRezultatSentry As String   ' v3.81: REZOLVAT / APROBARE / PROBLEMA: ... / OPRIT: ... (pentru Sentry)
Private mListaOpen As Boolean       ' coada incarcata din Open, cu reverificare inainte de fiecare tichet
Private mTichetDinLista As String   ' numarul curent al cozii, inclusiv cand TichetAles e gol
Private mSistemDupaFormular As Boolean  ' Process tickets mode: sistemul se alege dupa formularul descarcat
Private mUltimaWeb As LongPtr       ' fereastra browserului din fata dupa ultimul pas WEB (de ex. bara Ctrl+F)
Private mSarBloc As String          ' DACA cu valoare goala: pasii urmatori din acest bloc se sar
Private mReluareBloc As String      ' v3.98: VERIFICA a gasit alt camp: blocul de la care se reia (dupa pas)
Private mReluate As String          ' v3.98: ;rand; pasii VERIFICA care au reluat deja o data (in formularul curent)
Private mReluareMotiv As String     ' v3.98: ce a gasit VERIFICA (pentru mesajul de oprire daca reluarea nu se poate)
Private mReluareH As LongPtr        ' v3.98: fereastra SAP din care se iese cu /n
Private mReluareFaraScb As Boolean  ' v4.12: reluarea e fara SCB (comanda de la capat, fara ritm prudent)
Private mRezPas As String           ' ce s-a intamplat la pas, daca nu "ok" (pentru raportul cu poze)
Private mMesajUnblock As String     ' PT: Approval Framework aparut la salvare -> doar comanda creata (needs unblock)
Private mAprobare As String         ' v3.77: randul raportului final pentru comanda care cere aprobare (tichet -> comanda)
Private mTichetStare As String      ' v3.77: starea tichetului la preluare (Open, Awaiting Info, ...), pentru diagnostic
Private mClientCurent As String     ' v3.77: clientul (Sold-to) scris din {F:AG-Nr}, pentru mesajul de aprobare
Private mUrmatorulDinLista As String    ' v3.77: tichetul de dupa cel curent in lista ("" = ultimul sau nu e lista)
Private mTichetInternalUser As String   ' v3.78: Internal User-ul tichetului (aprobarea ServiceNow)
Private mMesajAprobareSN As String      ' v3.78: tichetul se opreste inainte de SAP (aprobare ServiceNow ceruta / in asteptare)
Private mTichetInchis As Boolean        ' v3.79: tichetul rularii e inchis (TICHET INCHIS scris): o oprire de acum nu-l mai atinge
' v4.05: lista de tichete: tichetele cu factura facuta care asteapta mailul ei (FACTURA_MAIL amanat)
Private mAmanate As Collection          ' cate un Array (A_TICHET...A_FORMULAR) pe tichet, in ordinea amanarii
Private mAmanatAcum As Boolean          ' tichetul curent tocmai a fost amanat: lista trece la urmatorul
Private mMailOdata As Boolean           ' urmatorul FACTURA_MAIL: o singura cautare (fara asteptare si fara eroare)
Private mMailLimita As Date             ' urmatorul FACTURA_MAIL: asteapta pana atunci (0 = MailFacturaMin de acum)
Private mMailLipsa As Boolean           ' ultimul FACTURA_MAIL (o singura cautare) nu a gasit mailul
' v3.85: Intercompany_EP1 - formularele tichetului (Primary / Secondary / Tertiary Attachment), o factura pe formular
Private mIcNr As Long                   ' cate formulare intercompany are rularea (0 = nu e intercompany)
Private mIcIdx As Long                  ' formularul in lucru (1..mIcNr)
Private mIcCale() As String             ' fisierul descarcat al fiecarui formular
Private mIcNume() As String             ' numele atasamentului (ordinea formularelor in binder)
Private mIcRand() As String             ' randul formularului din Description (PO-ul lui)
Private mIcPo() As String               ' PO-ul formularului (din Description sau cerut)
Private mIcFactura() As String          ' factura facuta pentru formular
Private mIcClient As String             ' clientul din Description (sau cerut), acelasi pe tot tichetul
Private mIcDescriere As String          ' Description-ul tichetului
Private mIcAtasPrimar As String         ' sys_id-ul Primary Attachment (descarcat de TICHET_DESCHIDE)
Private mIcRandStart As Long            ' randul (in v) al pasului ASTEAPTA_FISIER: formularul urmator reia de dupa el
Private mIcSalt As Boolean              ' FORMULAR_URMATOR a incarcat alt formular: rularea reia de la mIcRandStart
Private mIcContinuareOk As Boolean      ' "Continua de la pasul": tichetul verificat (un singur formular intercompany)
' v3.77: "Continua lista" (Panou) dupa oprirea unui tichet din lista: raportul final continua de unde a ramas
Private mContCerere As Boolean      ' butonul a cerut continuarea (preluata de RuleazaFlux)
Private mContBaza As Long           ' cate tichete din lista se procesasera inainte, cu cel oprit
Private mContReusite As Long
Private mContNProbleme As Long
Private mContProbleme As String
Private mContAprobari As String
Private mContProblemaTichet As String   ' randul raportului pentru tichetul oprit (daca il sari)
Private mContDejaNumarat As Boolean     ' tichetul oprit e deja numarat (si scris) in mContProbleme
' pasul in lucru (pentru poze si pentru "Invata diferenta")
Private mPasCurent As Long
Private mBlocCurent As String
Private mFerCurent As String
Private mTitluCurent As String
Private mActCurent As String
Private mValCurent As String
Private mKCurent As Long
' pas cu pas (debugging)
Private mCererePasCuPas As Boolean  ' butonul "Pasi la 5 s" a pornit rularea
Private mPasCuPas As Boolean        ' rularea curenta asteapta DebugPauzaSec inainte de fiecare pas
Private mPasCerut As Boolean        ' butonul a fost apasat cat ruleaza (pauza / continua)
Private mPauza As Boolean           ' numaratoarea e oprita (pauza)
' rulare cu poze
Private mCererePoze As Boolean      ' butonul "Rulare cu poze"
Private mCuPoze As Boolean          ' rularea curenta face poze
Private mDosarPoze As String
Private mRaport As String           ' rulare.txt
Private mRandLog As Long            ' primul rand din Log al rularii
Private mTStartPoze As Double
Private Const PAUZA_POZA_SEC As Double = 0.35   ' dupa pas, inainte de poza: SAP deseneaza ecranul
Private Const SARIT_NECONFIRMAT As String = "sarit (nu ai confirmat procesarea)"   ' v3.77: tichet care nu e Open
' v4.05: tichetele amanate la FACTURA_MAIL (Config FacturaMailInFundal): campurile fiecaruia in mAmanate
Private Const A_TICHET As Long = 0
Private Const A_SYSID As Long = 1
Private Const A_TITLU As Long = 2
Private Const A_CALE As Long = 3
Private Const A_SISTEM As Long = 4
Private Const A_FACTURI As Long = 5
Private Const A_COMENZI As Long = 6
Private Const A_LIMITA As Long = 7
Private Const A_PASI As Long = 8
Private Const A_SABLON As Long = 9
Private Const A_FORMULAR As Long = 10

Public Function InRulare() As Boolean
    InRulare = mRuleaza
End Function

' Fisierul descarcat de ultima rulare in Process tickets mode ("" = niciunul inca), pentru Panou.
Public Function FisierDescarcat() As String
    If mDescarcare Then FisierDescarcat = mCale
End Function

' Reseteaza starea unei rulari oprite (cand apesi OPRESTE dupa o oprire, ca sa incepi cu alt tichet).
Public Sub ReseteazaRulareOprita()
    If mRuleaza Then Exit Sub
    mCale = ""
    mTichet = ""
    mTichetInchis = False
    mFormularTichet = ""
    mTichetSysId = ""
    mTichetTitlu = ""
    mTichetStare = ""
    mClientCurent = ""
    mComenzi = ""
    mClientiComenzi = ""
    mFacturi = ""
    mCodTva = ""
    ReseteazaIntercompany
    mDeLa = 0
    mCerereDeLa = 0
    mPasCurent = 0
    mRandPas = 0
    If Not mFoaiePasi Is Nothing Then
        On Error Resume Next
        EditorPasi.StareRulareInceput mFoaiePasi
        On Error GoTo 0
    End If
    Set mFoaiePasi = Nothing
End Sub

' ASTEAPTA_LISTA: lista de istoric a SAP (TypeAheadPopup) apare singura, cu o mica intarziere, sub
' campul in care s-a scris (de ex. moneda EUR). Daca tastele pasului urmator ajung inaintea ei, SAP
' le ia ca pe un ENTER. O astept sa apara (cel mult maxMs, implicit 1500), apoi inca 200 ms sa se
' aseze; daca nu apare (istoricul oprit, nimic de propus), merg mai departe.
Private Sub AsteaptaListaIstoric(ByVal maxMs As Long, ByVal pas As String)
    Dim t0 As Double, t1 As Double

    If maxMs <= 0 Then maxMs = 1500
    t0 = Cronometru()
    Do
        If SapNavigare.EsteListaIstoric(GetForegroundWindow()) Then
            t1 = Cronometru()
            Do While Cronometru() - t1 < 0.2
                Tastatura.VerificaOprire
                PompaMesaje
                Sleep 20
            Loop
            Jurnal.Scrie pas, "lista de istoric a SAP a aparut dupa " & Format$((t1 - t0) * 1000, "0") & " ms"
            mRezPas = "lista de istoric a aparut"
            Exit Sub
        End If
        If (Cronometru() - t0) * 1000 >= maxMs Then Exit Do
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 20
    Loop
    Jurnal.Scrie pas, "lista de istoric a SAP nu a aparut in " & maxMs & " ms: merg mai departe"
    mRezPas = "lista de istoric nu a aparut"
End Sub

' Sistemul cu care ar rula fisierul (pentru Panou), fara sa schimbe nimic: un formular invatat ->
' sistemul lui (de ex. template PT -> PT); alt fisier, cand sistemul activ scrie din formular ->
' singurul sistem fara formular (de ex. S4). "" = ramane sistemul activ (sau formularul seamana,
' dar difera: atunci Panoul spune asta, iar PORNESTE se opreste inainte de SAP).
Public Function SistemPentruFisier(ByVal cale As String) As String
    Dim st As String

    On Error GoTo Gata
    If Len(cale) = 0 Then Exit Function
    st = Sabloane.Recunoaste(cale)
    If st = SablonLogica.REC_DA Or (st = SablonLogica.REC_VARIANTA And Sabloane.VariantaMassUpload()) Then
        If Len(Sabloane.SistemCurent()) > 0 Then
            If ProfilExista(Sabloane.SistemCurent()) Then SistemPentruFisier = Sabloane.SistemCurent()
        End If
    ElseIf st = SablonLogica.REC_NU Then
        If PasiCuFormular(Setari.ProfilActiv()) Then SistemPentruFisier = SistemFaraFormular()
    End If
Gata:
End Function

' Tichetul ultimei rulari in Process tickets mode ("" = necitit inca).
' Panou (v3.37): in Process tickets mode niciun sistem nu e aratat ca ales pana cand formularul
' din tichet nu-l alege, in rulare.
Public Function SistemAlesInRulare() As Boolean
    SistemAlesInRulare = mRuleaza And Not mSistemDupaFormular
End Function

Public Function TichetCurent() As String
    TichetCurent = mTichet
End Function

' Butonul "Pasi la 5 s": ca PORNESTE (in modul ales: Test sau Real), dar robotul asteapta
' DebugPauzaSec (5 s) inainte de fiecare pas, cu numaratoarea pe buton. Apasat cat ruleaza =
' pauza / continua.
Public Sub RuleazaPasCuPas()
    If mRuleaza Then
        If mPasCuPas Then mPasCerut = True
        Exit Sub
    End If
    mCererePasCuPas = True
    RuleazaFlux
    mCererePasCuPas = False
End Sub

' Robotul ruleaza cu pauza inainte de fiecare pas (butonul din Panou inseamna pauza / continua)?
Public Function InPasCuPas() As Boolean
    InPasCuPas = (mRuleaza And mPasCuPas)
End Function

' Butonul "Rulare cu poze": ca PORNESTE, in modul ales in Panou (Test sau Real), dar cu o
' poza a ecranului SAP dupa fiecare pas si o arhiva .zip la sfarsit, pentru verificare.
Public Sub RuleazaCuPoze()
    If mRuleaza Then Exit Sub
    mCererePoze = True
    RuleazaFlux
    mCererePoze = False
End Sub

' ---------------------------------------------------------------------
'  Ruleaza pasii.
' ---------------------------------------------------------------------
' "Continua de la pasul N" (Panou): rularea intrerupta continua de la pasul N pana la sfarsit
' (cu inchiderea tichetului). Fisierul, tichetul, comenzile si facturile vin din foaia Rezultate.
Public Sub RuleazaDeLaPas(ByVal nrPas As Long)
    If mRuleaza Then Exit Sub
    mCerereDeLa = nrPas
    RuleazaFlux
End Sub

' v3.81 (SENTRY MODE): un singur tichet, rulat ca o lista (problemele se sar si se scriu, fara ferestre de raport la sfarsit).
' acceptaNou = tichetul tocmai luat cu Assign to me poate fi New. -> RezultatSentry. Pregatirea Panoului: Interfata.
Public Function RuleazaDinSentry(ByVal numar As String, ByVal acceptaNou As Boolean) As String
    mSentry = True
    mSentryAcceptNou = ""
    If acceptaNou Then mSentryAcceptNou = UCase$(Trim$(numar))
    mRezultatSentry = ""
    RuleazaFlux
    mSentry = False
    mSentryAcceptNou = ""
    If Len(mRezultatSentry) = 0 Then mRezultatSentry = "OPRIT: rularea nu a pornit"
    RuleazaDinSentry = mRezultatSentry
End Function

Public Function RezultatSentry() As String
    RezultatSentry = mRezultatSentry
End Function

Public Sub RuleazaFlux()
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long, total As Long, k As Long
    Dim nrErr As Long, srcErr As String, descr As String
    Dim pas As String
    Dim fer As String, titlu As String, act As String, valoare As String
    Dim creeaza As String
    Dim timeoutSec As Double
    Dim dryRun As Boolean
    Dim opritLaLimita As Boolean
    Dim pasiExtinsi As Boolean, pozitiePt As Long
    Dim panaLa As Long, nrPas As Long
    Dim documentCreat As Boolean
    Dim cale As String
    Dim mesajFinal As String
    Dim sarite As String
    Dim detectat As String, formular As String
    Dim tStart As Double, tPanou As Double
    Dim cuPoze As Boolean, sarPopup As Boolean, sarDaca As Boolean, invata As Boolean, lipit As Boolean
    Dim descriereLogon As String
    Dim zip As String
    Dim raspuns As VbMsgBoxResult
    Dim stare As Variant
    Dim listaTichete As String, coada() As String, restLista As String, problemeLista As String
    Dim tichetProb As String, motivProb As String
    Dim totalLista As Long, idxLista As Long, reusiteLista As Long, nProblemeLista As Long
    Dim tStartLista As Double
    Dim raportLista As Boolean
    Dim aprobariLista As String, ramase As String, mesajOprire As String
    Dim bazaLista As Long
    Dim continuare As Boolean, dejaNumarat As Boolean
    Dim intreTichete As Boolean, dupaInchidere As Boolean, tichetNumarat As Boolean   ' v3.79
    Dim textEnergie As String, textRaport As String                                     ' v4.01
    Dim cutie As String                                                                 ' v4.02
    Dim mailFacut As Boolean, textAmanate As String                                     ' v4.05

    If mRuleaza Then Exit Sub
    mDeLa = mCerereDeLa
    mCerereDeLa = 0

    On Error GoTo Eroare
    ' pas cu pas face si poze (debugging): dupa fiecare pas, ca "Rulare cu poze"
    cuPoze = mCererePoze Or mCererePasCuPas
    mCererePoze = False
    mCuPoze = False
    mPasCuPas = mCererePasCuPas
    mCererePasCuPas = False
    mPasCerut = False
    mPauza = False
    mModLista = False
    mListaOpen = False
    mTichetDinLista = ""
    tStartLista = Cronometru()
    If mDeLa = 0 And EditorPasi.ModTichete() Then
        listaTichete = BrowserLogica.ListaTicheteCurata(Setari.CfgOptional("TichetAles", ""))
        mListaOpen = (Len(listaTichete) = 0 And Setari.CfgBoolOptional("TicheteToateOpen", False))
    End If
    ' v3.77: "Continua lista" porneste raportul de unde a ramas lista oprita; o rulare noua o uita
    continuare = (mContCerere And mDeLa = 0 And Len(listaTichete) > 0)
    mContCerere = False
    If continuare Then
        bazaLista = mContBaza
        reusiteLista = mContReusite
        nProblemeLista = mContNProbleme
        problemeLista = mContProbleme
        aprobariLista = mContAprobari
    End If
    If mDeLa = 0 Then UitaListaOprita
    Set mAmanate = Nothing                      ' v4.05: o rulare noua nu are tichete amanate (cele vechi au DE VERIFICAT)
    mAmanatAcum = False

IncepeTichetLista:
    k = 0
    r = 0
    nrPas = 0
    documentCreat = False
    opritLaLimita = False
    pasiExtinsi = False
    mModLista = False
    mTichetDinLista = ""
    mTichet = ""
    mTichetInchis = False
    tichetNumarat = False
    mTichetStare = ""
    mClientCurent = ""
    mAprobare = ""
    mUrmatorulDinLista = ""
    mSapActivat = False
    mPasCurent = 0
    mRuleaza = True
    Energie.StartRulare                         ' v4.01: ceas 1 ms, fara economie de energie si fara sleep pana la sfarsitul listei
    CutieNeagra.Start                           ' v4.02: ultimele ecrane ale tichetului, in memorie
    If idxLista = 0 Then Tastatura.ResetOprire
    mRandPas = 0
    Set mFoaiePasi = Nothing
    pas = "Licenta"
    If Licenta.EsteBlocat() Then Err.Raise ERR_CONFIG, "Flux", Licenta.MesajBlocat()
    pas = "Pregatire"
    Foi.GolesteFiltrulRezultate                 ' sub un filtru, ultimul rand din Rezultate ar fi gresit
    If idxLista = 0 Then Jurnal.ArhiveazaDacaMare   ' v3.79 (N4): Log-ul peste 20.000 de randuri -> fisier text
    Interfata.Stare "Pregatire..."
    If mPasCuPas Then Interfata.EtichetaPasCuPas True

    Setari.InvalideazaCache
    If idxLista = 0 And mDeLa = 0 Then
        pas = "Instalare automata"
        Binder.InstaleazaDependinte             ' v3.92: o data pe sesiune; ce lipseste se instaleaza, rularea merge mai departe
        pas = "Pregatire"
    End If
    If idxLista = 0 Then
        If mListaOpen Then
            pas = "Lista tichete Open"
            Tastatura.VerificaOprire
            Interfata.Stare "Tichete: incarc lista tichetelor Open..."
            Browser.Porneste
            listaTichete = Tichete.ListaTicheteOpen()
            If Len(listaTichete) = 0 Then
                mesajFinal = "Nu ai niciun tichet Open in ServiceNow."
                GoTo FinalRulare
            End If
            pas = "Pregatire"
        End If
        If Len(listaTichete) > 0 Then
            coada = Split(listaTichete, ", ")
            totalLista = UBound(coada) + 1
            raportLista = (mListaOpen Or totalLista > 1 Or continuare Or mSentry)     ' v3.81: Sentry = lista de un tichet
            If raportLista And Not mListaOpen Then Setari.CfgSet "TichetAles", listaTichete
        End If
    End If
    If raportLista Then
        idxLista = idxLista + 1
        mTichetDinLista = coada(idxLista - 1)
        If idxLista < totalLista Then mUrmatorulDinLista = coada(idxLista)
        mModLista = True
        Jurnal.Scrie "Flux", "LISTA TICHETE (" & (idxLista + bazaLista) & "/" & (totalLista + bazaLista) & "): " & mTichetDinLista
    End If
    mPornire = Now
    mFormularTichet = ""
    mTichetSysId = ""
    mTichetTitlu = ""
    mCodTva = ""                                ' inainte de VerificaFormular: A4/A0 ales acolo tine toata rularea
    ReseteazaIntercompany                       ' v3.85: formularele intercompany ale tichetului
    mUltimaWeb = 0
    mSistemDupaFormular = False
    mMesajUnblock = ""
    mMesajAprobareSN = ""                       ' v3.78
    mAprobare = ""
    mTichetInternalUser = ""

    ' Process tickets mode: sistemul SAP nu se stie inca; il alege formularul descarcat din tichet
    ' (FormularDescarcat). Pana atunci ruleaza blocul Tichet, acelasi la toate sistemele: daca
    ' sistemul activ nu-l are, il iau de la primul sistem care il are. Process files mode: blocul se sare.
    If EditorPasi.ModTichete() And mDeLa = 0 Then
        Setari.CfgSet "SistemActiv", ""                 ' v3.46: gol pana alege formularul (Panou: niciun sistem)
        Setari.InvalideazaCache
        If Len(EditorPasi.BlocuriTichetSistem(Setari.ProfilActiv())) = 0 Then
            detectat = SistemCuTichete()
            If Len(detectat) = 0 Then
                Err.Raise ERR_CONFIG, "Flux", "Process tickets mode: niciun sistem nu are pasii de tichete (blocul Tichet, cu pasi WEB " & _
                          "sau TICHET_DESCHIDE si ASTEAPTA_FISIER). Alege Process files mode in Panou."
            End If
            Setari.CfgSet "SistemActiv", detectat
            Setari.InvalideazaCache
            detectat = ""
        End If
        mSistemDupaFormular = True
    End If

    ' Pasii descarca singuri fisierul de intrare (ASTEAPTA_FISIER, de ex. formularul din
    ' tichet): fisierul din Downloads de acum nu conteaza.
    ' Continuare: fisierul rularii intrerupte, nu cel descarcat acum.
    If mDeLa > 0 Then
        mDescarcare = False
    Else
        mDescarcare = SistemCuDescarcare(Setari.ProfilActiv(), EditorPasi.BlocuriSariteEfective(Setari.ProfilActiv()), mListaOpen)
    End If
    If mListaOpen And Not mDescarcare Then
        mModLista = False
        Err.Raise ERR_CONFIG, "Flux", "Lista Open cere pasii activi TICHET_DESCHIDE si ASTEAPTA_FISIER, in aceasta ordine."
    End If
    If mDescarcare Then
        cale = ""
        mCale = ""
        Interfata.ActualizeazaSigur
        Interfata.Stare "Process tickets mode: iau formularul din tichet; sistemul SAP se alege dupa el."
    Else
        ' Fisierul de intrare: ultimul din Downloads sau cel ales manual.
        If mDeLa > 0 Then cale = CaleContinuare() Else cale = Fisier.CaleIntrare()
        mCale = cale

        ' Un formular invatat (foaia Sabloane) alege singur sistemul cu pasii lui;
        ' unul care seamana, dar difera, se opreste aici (inainte de SAP).
        pas = "Formular"
        Interfata.Stare "Verific fisierul de intrare..."
        formular = Sabloane.PregatesteRulare(cale)
        If Sabloane.EsteCererePdf() And mDeLa = 0 And Not dryRun Then
            Err.Raise ERR_CONFIG, "Flux", "Pentru o cerere PDF in Real, porneste din tichetul ServiceNow (Process tickets mode)."
        End If
        pas = "Pregatire"
        If Len(formular) > 0 Then
            Interfata.ActualizeazaSigur
            Interfata.Stare formular
        ElseIf PasiCuFormular(Setari.ProfilActiv()) Then
            ' fisierul nu e un formular invatat: nu-l poate rula un sistem cu pasi din formular
            ' ({F:...}, de ex. PT ramas de la rularea trecuta), ci singurul sistem fara formular
            ' (de ex. S4, care incarca fisierul)
            detectat = SistemFaraFormular()
            If Len(detectat) > 0 And (StrComp(detectat, Setari.ProfilActiv(), vbTextCompare) <> 0 Or Setari.ProfilGol()) Then
                Setari.CfgSet "SistemActiv", detectat
                Setari.InvalideazaCache
                Interfata.ActualizeazaSigur
                Interfata.Stare "Fisierul nu e un formular invatat: rulez cu sistemul " & detectat
            End If
        End If
        ' sistemul ales dupa fisier isi descarca singur formularul (de ex. din tichet)
        If mDeLa = 0 Then mDescarcare = SistemCuDescarcare(Setari.ProfilActiv(), EditorPasi.BlocuriSariteEfective(Setari.ProfilActiv()))
        If mDescarcare Then
            cale = ""
            mCale = ""
        End If

    End If
    Setari.VerificaProfil
    mSistem = Setari.ProfilActiv()
    Set ws = Setari.FoaiePasiActiva()
    ' blocurile sarite din Panou, plus modul de procesare (tichete / fisiere)
    sarite = EditorPasi.BlocuriSariteEfective(mSistem)
    dryRun = Setari.CfgBool("DryRun")
    mDryRun = dryRun
    panaLa = Setari.CfgNum("RuleazaPanaLaPasul")
    If mDeLa > 0 Then
        ' ce stia rularea intrerupta; blocurile de tichete ruleaza daca fisierul are un tichet
        stare = StareDinRezultate(cale)
        If Len(stare(0)) > 0 Then sarite = FaraBlocuriTichet(mSistem, sarite)
        If panaLa > 0 And panaLa < mDeLa Then panaLa = 0      ' "Opreste dupa pasul" de dinainte de N: pana la sfarsit
    End If
    If Fisier.SursaAutomata() And Not mDescarcare And mDeLa = 0 Then Setari.CfgSet "CaleFisier", cale    ' ca sa se vada si in Config ce s-a folosit

    v = EditorPasi.CitestePasi(ws)
    ValideazaPasi ws, v
    If Not mDescarcare Then Call PregatestePozitiiPt(v)
    total = NumarPasiDeRulat(v, sarite)
    If total = 0 Then Err.Raise ERR_CONFIG, "Flux", "Nu am niciun pas de rulat: toti sunt inactivi sau in blocuri sarite (Panou)."
    ' formularul descarcat in rulare se verifica la pasul ASTEAPTA_FISIER
    If Not mDescarcare Then
        If Not VerificaFormular(v, sarite) Then
            Renunta
            Exit Sub
        End If
    End If
    If mDeLa > 0 Then
        PregatesteContinuarea v, sarite
        total = NumarPasiDeRulat(v, sarite)
        If MsgBox("CONTINUA DE LA PASUL " & mDeLa & " pana la sfarsit (" & total & " pasi), " & _
                  IIf(dryRun, "in modul Test.", "in modul REAL: se pot crea documente.") & vbCrLf & vbCrLf & _
                  IIf(panaLa > 0, "(Opreste dupa pasul " & panaLa & ", cum e in Panou.)" & vbCrLf, "") & _
                  "Sistem: " & mSistem & vbCrLf & "Fisier: " & cale & vbCrLf & _
                  "Tichet: " & IIf(Len(stare(0)) > 0, stare(0), "(niciunul in Rezultate: nu inchid niciun tichet)") & vbCrLf & _
                  "Comenzi din Rezultate: " & IIf(Len(stare(1)) > 0, Replace(stare(1), vbCrLf, ", "), "(niciuna)") & vbCrLf & _
                  "Facturi din Rezultate: " & IIf(Len(stare(2)) > 0, Replace(stare(2), vbCrLf, ", "), "(niciuna)") & vbCrLf & vbCrLf & _
                  "Pasii de dinainte de " & mDeLa & " NU se mai fac: SAP trebuie sa fie deja pe ecranul pasului " & mDeLa & "." & _
                  vbCrLf & "Continui?", vbOKCancel + vbDefaultButton2 + IIf(dryRun, vbQuestion, vbExclamation), "Robot SAP") <> vbOK Then
            Renunta
            Exit Sub
        End If
    End If

    If Not dryRun And mDeLa = 0 Then
        If Not mDescarcare And AFostProcesat(cale) Then
            If MsgBox("Fisierul acesta apare deja in foaia Rezultate ca procesat:" & vbCrLf & cale & vbCrLf & vbCrLf & _
                      "Daca il rulezi din nou, se pot crea comenzi DUBLE." & vbCrLf & "Continui?", _
                      vbYesNo + vbDefaultButton2 + vbExclamation, "Robot SAP") <> vbYes Then
                Renunta
                Exit Sub
            End If
        End If
    End If

    mComenzi = ""
    mClientiComenzi = ""
    mFacturi = ""
    mCreate = ";"
    mCitite = ";"
    mDupaLiniste = False
    mPasulCreeaza = False
    mPasAnteriorCreeaza = False
    mTipCreeazaPas = ""
    mTipCreeazaAnterior = ""
    mUltimeleTaste = ""
    mListaIstoric = 0
    mPopupLipsa = ""
    mSarBloc = ""
    mReluareBloc = ""
    mReluate = ""
    mReluareMotiv = ""
    mReluareH = 0
    mReluareFaraScb = False
    SapRitm.StartRulare                  ' v3.98: ritmul dupa SAP de la zero (fara modul prudent)
    SapServer.StartRulare                ' v4.03: contoarele I/O ale SAP Logon dupa ENTER / F-uri
    Tastatura.UitaTaste
    SapNavigare.CereAmprenta False
    SapNavigare.ListaIstoricVazuta
    mStamp = Format$(Now, "yyyymmdd_hhnnss")
    If mDeLa > 0 Then
        mTichet = stare(0)
        mComenzi = stare(1)
        mFacturi = stare(2)
    End If

    Tastatura.VerificaOprire
    Tastatura.AsteaptaModificatoriLiberi
    If PrimulPasWeb(v, sarite) Then
        ' rularea incepe in browser (de ex. tichetul): SAP il deschid si il aduc la primul pas SAP
        mSapActivat = False
    Else
        Interfata.Stare "Aduc SAP in prim-plan..."
        ' SAP nu e deschis pentru sistemul rularii: il deschid din SAP Logon (Ctrl+F, SID, ENTER)
        If SapNavigare.DeschideSistemDacaLipseste(descriereLogon) Then Jurnal.Scrie "Flux", descriereLogon
        SapNavigare.OferaSid                ' SID-ul copiat de la alt sistem: propune-l pe cel deschis
        Energie.PentruSap SapNavigare.ActiveazaSap()     ' v4.01: SAP fara economie de energie cat ruleaza robotul
        mSapActivat = True
    End If
    Jurnal.Scrie "Flux", "START. Sistem=" & IIf(mSistemDupaFormular, "(dupa formularul din tichet; pasii tichetului din " & mSistem & ")", mSistem) & _
                         ", DryRun=" & IIf(dryRun, "DA", "NU") & ", fisier=" & IIf(mDescarcare, "(descarcat in rulare)", cale) & _
                         IIf(Len(sarite) > 0, ", blocuri sarite=" & sarite, "") & _
                         IIf(Len(detectat) > 0, ", sistem ales dupa fisier", "")
    If mDeLa > 0 Then
        Jurnal.Scrie "Flux", "CONTINUA DE LA PASUL " & mDeLa & " (Panou). Din Rezultate: tichet=" & IIf(Len(mTichet) > 0, mTichet, "-") & _
                             ", comenzi=" & IIf(Len(mComenzi) > 0, Replace(mComenzi, vbCrLf, ", "), "-") & _
                             ", facturi=" & IIf(Len(mFacturi) > 0, Replace(mFacturi, vbCrLf, ", "), "-") & _
                             IIf(Len(mComenzi) > 0, ". Clientii comenzilor nu sunt in Rezultate: un export de facturi de acum le lasa in ordinea din SAP.", "")
    End If
    If Len(formular) > 0 Then Jurnal.Scrie "Flux", formular
    Jurnal.Scrie "Flux", SapRitm.DescriereStart()
    textEnergie = Energie.DescriereStart()          ' v4.01: o data pe lista
    If Len(textEnergie) > 0 Then Jurnal.Scrie "Flux", textEnergie
    textEnergie = SapServer.DescriereStart()        ' v4.03
    If Len(textEnergie) > 0 Then Jurnal.Scrie "Flux", textEnergie
    ScrieLente "Flux"
    If cuPoze And Not mCuPoze Then PornestePoze cale, dryRun, sarite

    ' Panoul: bara pe blocuri si totalul (dupa confirmari: o rulare anulata lasa Panoul cum era)
    Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, 1), total
    ' starea pasilor pe foaie: se goleste acum; fiecare pas se coloreaza cand ruleaza
    Set mFoaiePasi = ws
    mRandPas = 0
    EditorPasi.StareRulareInceput mFoaiePasi
    Interfata.ActualizeazaSigur                    ' Panou: sistemul rularii

    tStart = Cronometru()
    mesajFinal = "Toti pasii au fost parcursi."

    ' Do, nu For: in Process tickets mode formularul descarcat poate alege alt sistem, iar
    ' rularea continua cu pasii lui (v, r, sarite si total se schimba in FormularDescarcat)
    r = 0
    Do While r < UBound(v, 1)
        r = r + 1
        If DeRulat(v, r, sarite) Then
            nrPas = CLng(v(r, P_NR))
            k = k + 1
            fer = UCase$(Trim$(CStr(v(r, P_FER))))
            titlu = Trim$(CStr(v(r, P_TITLU)))
            act = UCase$(Trim$(CStr(v(r, P_ACT))))
            valoare = CStr(v(r, P_VAL))
            creeaza = UCase$(Trim$(CStr(v(r, P_CREEAZA))))
            timeoutSec = -1
            If Len(Trim$(CStr(v(r, P_TIMEOUT)))) > 0 Then
                If IsNumeric(v(r, P_TIMEOUT)) Then timeoutSec = CDbl(v(r, P_TIMEOUT))
            End If
            pas = "Pas " & nrPas
            mPasCurent = nrPas
            mRandPas = r
            pasiExtinsi = (UBound(v, 2) >= PtPasi.P_POZITIE_PT)
            If pasiExtinsi Then
                mRandPas = CLng(v(r, PtPasi.P_RAND_SURSA))
                pozitiePt = CLng(v(r, PtPasi.P_POZITIE_PT))
                If pozitiePt > 0 Then pas = pas & " (material " & pozitiePt & ")"
            End If
            mKCurent = k
            mBlocCurent = Trim$(CStr(v(r, P_BLOC)))
            mFerCurent = fer
            mTitluCurent = titlu
            mActCurent = act
            mValCurent = valoare
            tPanou = Cronometru()
            Interfata.Progres k, total, pas & ":  " & act & "  " & Left$(Trim$(valoare), 40) & _
                                        IIf(Len(titlu) > 0, "   [" & titlu & "]", "")
            Jurnal.NotaLenta "actualizare Panou", Cronometru() - tPanou

            ' pasii de pe un popup optional care nu a aparut (acelasi titlu, imediat dupa el) se sar
            sarPopup = False
            If Len(mPopupLipsa) > 0 Then
                If fer = "POPUP" And act <> "TASTE_DACA_APARE" And StrComp(titlu, mPopupLipsa, vbTextCompare) = 0 Then
                    sarPopup = True
                Else
                    mPopupLipsa = ""
                End If
            End If
            ' pasii de dupa un DACA cu valoare goala, din acelasi bloc, se sar
            sarDaca = False
            If Len(mSarBloc) > 0 Then
                If StrComp(mBlocCurent, mSarBloc, vbTextCompare) = 0 Then
                    sarDaca = True
                Else
                    mSarBloc = ""
                End If
            End If

            ' pasi la 5 s: numaratoarea inversa pe buton (daca Excel ia focusul, il refac mai jos).
            ' Un pas URMATORUL ramane lipit de textul de dinainte: fara pauza si fara readucerea SAP
            ' in fata, care ar inchide lista de istoric (atunci SAP nu sare, dar URMATORUL n-ar mai sti).
            lipit = mPasCuPas And InterpretorLogica.PasLipitDeAnterior(act, valoare)
            If mPasCuPas And Not sarPopup And Not sarDaca And Not lipit Then AsteaptaUrmatorulPas k, total, nrPas, act, valoare, fer, titlu

          If sarPopup Or sarDaca Then EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_SARIT
          If sarPopup Then
            Jurnal.Scrie pas, "sar peste pas: e pe fereastra optionala '" & titlu & "', care nu a aparut"
            If mCuPoze Then PozaPas "sarit: fereastra optionala nu a aparut", False
          ElseIf sarDaca Then
            Jurnal.Scrie pas, "sar peste pas: blocul '" & mBlocCurent & "' ruleaza doar DACA valoarea lui e completata in formular"
            If mCuPoze Then PozaPas "sarit: conditia DACA a blocului " & mBlocCurent & " e goala", False
          Else
            If Len(creeaza) > 0 Then
                If dryRun Then
                    EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_STOP_TEST
                    Jurnal.Scrie pas, "DryRun: oprit inainte de pasul care creeaza " & creeaza
                    mesajFinal = "DryRun terminat: m-am oprit inainte de pasul " & nrPas & _
                                 ", care creeaza " & creeaza & ". Nu s-a salvat nimic."
                    If mCuPoze Then PozaPas "Test: oprit aici, inainte de pasul care creeaza " & creeaza, False
                    Interfata.MarcheazaOprireVoita nrPas
                    Exit Do
                End If
                If creeaza = "FACTURA" Then
                    If Setari.CfgBool("ConfirmaFactura") Then
                        AduExcelInFata
                        If MsgBox("Urmeaza pasul " & nrPas & ", care creeaza FACTURI." & vbCrLf & _
                                  "Comenzi: " & Replace(mComenzi, vbCrLf, ", ") & vbCrLf & vbCrLf & "Continui?", _
                                  vbYesNo + vbDefaultButton2 + vbQuestion + vbSystemModal, "Robot SAP") <> vbYes Then
                            Err.Raise ERR_OPRIRE, "Flux", "Oprit de utilizator inainte de facturare."
                        End If
                        ActiveazaFereastra ClaseFereastra(fer), titlu
                    End If
                End If
            End If

            ' trecerea intre browser si SAP: aduc in fata fereastra pasului
            If fer = "WEB" Then
                ActiveazaBrowser titlu
                mSapActivat = False
            ElseIf fer = "SAP" Or fer = "POPUP" Then
                If Not mSapActivat Then
                    Interfata.Stare "Aduc SAP in prim-plan..."
                    If SapNavigare.DeschideSistemDacaLipseste(descriereLogon) Then Jurnal.Scrie pas, descriereLogon
                    Energie.PentruSap SapNavigare.ActiveazaSap()
                    mSapActivat = True
                End If
                ' pas cu pas: butonul din Excel a luat focusul; SAP (sau popup-ul lui deschis) inapoi in fata
                If mPasCuPas And Not lipit Then SapNavigare.ActiveazaSapCuPopup
            End If

            If act <> "ASTEAPTA_SCHIMBARE" Then
                SapNavigare.CereAmprenta (UrmatoareaActiune(v, r, sarite) = "ASTEAPTA_SCHIMBARE")
            End If
            mPasAnteriorCreeaza = mPasulCreeaza
            mPasulCreeaza = (Len(creeaza) > 0)
            mTipCreeazaAnterior = mTipCreeazaPas
            mTipCreeazaPas = creeaza
            mRezPas = ""
            EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_IN_LUCRU
            ' v4.05: lista de tichete, mailul facturii inca nu e in Inbox: tichetul asteapta, lista merge la urmatorul
            mailFacut = False
            If act = "FACTURA_MAIL" Then
                If AmanaFacturaMail(v, r, sarite, valoare, pas, mailFacut) Then
                    mAmanatAcum = True
                    EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_SARIT
                    Exit Do
                End If
            End If
            If Not mailFacut Then ExecutaPas fer, titlu, act, valoare, timeoutSec, pas
            If Len(creeaza) > 0 Then
                documentCreat = True
                If InStr(mCreate, ";" & creeaza & ";") = 0 Then mCreate = mCreate & creeaza & ";"
            End If
            Tastatura.VerificaOprire
            EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_OK
            ' bara de cautare (Ctrl+F) a browserului e alta fereastra: pas cu pas o aduc inapoi
            If fer = "WEB" Then mUltimaWeb = GetForegroundWindow()
            ' formularul descarcat alege sistemul si e verificat inainte de pasii SAP
            If act = "ASTEAPTA_FISIER" Then FormularDescarcat v, r, sarite, total, k, dryRun, pas
            ' v3.85: intercompany: formularul urmator al tichetului, de la F-22 (dupa pasul ASTEAPTA_FISIER)
            If act = "FORMULAR_URMATOR" And mIcSalt Then ReiaFormularUrmator v, r, sarite, total, k, pas
            ScrieLente pas
            ScrieListaIstoric pas
            ScrieRitm pas
            ' v3.98: VERIFICA a gasit valoarea in alt camp: iesire din tranzactie si blocul de la inceput, mai rar
            If Len(mReluareBloc) > 0 Then ReiaBlocDupaVerificare v, r, sarite, total, k, pas
            If mCuPoze Then
                PozaPas IIf(Len(mRezPas) > 0, mRezPas, "ok"), True
            Else
                CutieNeagra.Captura EtichetaCutie(IIf(Len(mRezPas) > 0, mRezPas, "ok"))     ' v4.02: cativa ms, in memorie
            End If
            If Len(mMesajUnblock) > 0 Or Len(mMesajAprobareSN) > 0 Then Exit Do
          End If

            If panaLa > 0 And nrPas >= panaLa Then
                Jurnal.Scrie pas, "Oprit la pasul cerut in Panou (Opreste dupa pasul)"
                mesajFinal = "M-am oprit dupa pasul " & nrPas & ", cum ai cerut in Panou."
                If mModLista Then Err.Raise ERR_OPRIRE, "Flux", "Oprit de utilizator (Opreste dupa pasul " & nrPas & " din Panou)."
                opritLaLimita = (Not dryRun And EditorPasi.ModTichete())
                Exit Do
            End If
        End If
    Loop

    Tastatura.VerificaOprire
    mRandPas = 0                                   ' pasii s-au terminat: o eroare de aici nu e a unui pas
    If mAmanatAcum Then
        ' v4.05: factura e facuta, tichetul asteapta mailul ei: il termin intre tichetele urmatoare sau la sfarsitul listei
        mAmanatAcum = False
        Jurnal.Scrie "Flux", "SFARSIT (AMANAT: asteapta mailul facturii) " & mTichet & ". Durata pana aici: " & _
                             Durata(Cronometru() - tStart) & "."
        On Error Resume Next
        If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
        On Error GoTo Eroare
        GoTo ContinuaLista
    End If
    If Len(mMesajAprobareSN) > 0 Then
        ' v3.78: tichetul cere / asteapta aprobarea ServiceNow: nu a intrat in SAP; in lista trece la urmatorul
        mesajFinal = mMesajAprobareSN & " Durata: " & Durata(Cronometru() - tStart) & "."
        Jurnal.Scrie "Flux", "SFARSIT (APROBARE SERVICENOW). " & mesajFinal
        aprobariLista = aprobariLista & IIf(Len(aprobariLista) > 0, vbCrLf, "") & "  - " & mAprobare
        If mModLista Then
            On Error Resume Next
            If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
            On Error GoTo Eroare
            GoTo ContinuaLista
        End If
        opritLaLimita = True
        GoTo FinalRulare
    End If
    If Len(mMesajUnblock) > 0 Then
        mesajFinal = mMesajUnblock & " Durata: " & Durata(Cronometru() - tStart) & "."
        Jurnal.Scrie "Flux", "SFARSIT (NECESITA APROBARE, needs unblock). " & mesajFinal
        ' v3.77: raportul final are o lista separata: tichet -> comanda (client), ca sa ceri aprobarea in tichet
        If Len(mAprobare) = 0 Then mAprobare = RezultateLogica.LinieAprobare(IIf(Len(mTichet) > 0, mTichet, mTichetDinLista), "", mClientCurent)
        aprobariLista = aprobariLista & IIf(Len(aprobariLista) > 0, vbCrLf, "") & "  - " & mAprobare
        If mModLista Then
            On Error Resume Next
            If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
            On Error GoTo Eroare
            GoTo ContinuaLista
        End If
        opritLaLimita = True
        GoTo FinalRulare
    End If
    If opritLaLimita Then
        If documentCreat Then ScrieRezultatSigur "DE VERIFICAT", pas & ": " & mesajFinal
    Else
        ScrieCreateFaraNumar
    End If
    mesajFinal = mesajFinal & " Durata: " & Durata(Cronometru() - tStart) & "."
    Jurnal.Scrie "Flux", "SFARSIT. " & mesajFinal
    If mListaIstoric > 0 Then
        Jurnal.Scrie "Flux", "Lista de istoric a SAP a aparut in " & mListaIstoric & " pasi. Robotul a trecut de ea, dar " & _
                             "fara ea merge mai sigur: SAP GUI > Options > Local Data > History > Off."
    End If
    If mModLista Then
        If dryRun And mSapActivat Then Call AsiguraEasyAccessDacaSapDeschis(True, False)
        reusiteLista = reusiteLista + 1
        tichetNumarat = True                        ' v3.79: o oprire in pauza de dupa el nu-l mai numara o data
        GoTo ContinuaLista
    End If
    GoTo FinalRulare

ContinuaLista:
    mModLista = False
    If Not mListaOpen Then
        restLista = BrowserLogica.RestTicheteDinLista(Setari.CfgOptional("TichetAles", ""), _
                    mTichetDinLista)
        Setari.CfgSet "TichetAles", restLista
    End If
    Foi.ActualizeazaRezumatSigur
    Interfata.ActualizeazaSigur
    If idxLista < totalLista Then
        ' v3.79: OPRESTE in pauza = lista oprita intre tichete; tichetul de dinainte e terminat si nu se mai atinge
        intreTichete = True
        TerminaAmanate False, reusiteLista, nProblemeLista, problemeLista     ' v4.05: cele al caror mail a venit
        AsteaptaIntreTichete PauzaIntreTichete(), coada(idxLista), idxLista + bazaLista, totalLista + bazaLista
        intreTichete = False
        GoTo IncepeTichetLista
    End If
    If Not mAmanate Is Nothing Then
        ' v4.05: sfarsitul listei: fiecare tichet amanat asteapta mailul facturii pana la limita lui
        intreTichete = True
        TerminaAmanate True, reusiteLista, nProblemeLista, problemeLista
        intreTichete = False
    End If

FinalRulare:
    mRuleaza = False
    Energie.StopRulare                              ' v4.01: totul revine cum era
    SapServer.StopRulare                            ' v4.03
    CutieNeagra.Elibereaza                          ' v4.02: nimic de salvat la un sfarsit normal
    mModLista = False
    mListaOpen = False
    mTichetDinLista = ""
    If raportLista Then
        On Error Resume Next
        If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
        If EditorPasi.ModTichete() Then
            Setari.CfgSet "SistemActiv", ""
            Setari.InvalideazaCache
        End If
        On Error GoTo Eroare
        mesajFinal = "Lista tichete terminata: " & reusiteLista & " rezolvate, " & _
                     IIf(Len(aprobariLista) > 0, (UBound(Split(aprobariLista, vbCrLf)) + 1) & " cer aprobare, ", "") & _
                     nProblemeLista & " cu probleme (din " & (totalLista + bazaLista) & "). Durata: " & _
                     Durata(Cronometru() - tStartLista) & "."
    End If
    zip = TerminaPoze("SFARSIT: " & mesajFinal)
    TerminaPasCuPas
    Interfata.StareFinala mesajFinal, Not opritLaLimita, nrPas
    Foi.ActualizeazaRezumatSigur
    Interfata.ActualizeazaSigur
    AduExcelInFata
    If raportLista And Not mSentry Then
        ' v4.01: Excel clipeste si (Config NotificareMail) un mail catre tine, inainte de fereastra raportului
        textRaport = RezultateLogica.TextRaportLista(totalLista + bazaLista, reusiteLista, nProblemeLista, problemeLista, aprobariLista)
        Notificari.Anunta "Robot SAP: " & mesajFinal, textRaport
    End If
    If mSentry Then
        ' v3.81: Sentry ruleaza nesupravegheat: raportul in Log, fara fereastra; Sentry citeste rezultatul
        If reusiteLista > 0 Then
            mRezultatSentry = "REZOLVAT"
        ElseIf Len(aprobariLista) > 0 Then
            mRezultatSentry = "APROBARE: " & Trim$(Replace(aprobariLista, vbCrLf, " "))
        ElseIf nProblemeLista > 0 Then
            mRezultatSentry = "PROBLEMA: " & Trim$(Replace(problemeLista, vbCrLf, " "))
        Else
            mRezultatSentry = "NIMIC: " & mesajFinal
        End If
        Jurnal.Scrie "Flux", "SENTRY: " & mRezultatSentry
    ElseIf raportLista Then
        AfiseazaRaportLista totalLista + bazaLista, reusiteLista, nProblemeLista, problemeLista, aprobariLista
    ElseIf Len(aprobariLista) > 0 Then
        AfiseazaAprobare aprobariLista
    End If
    If Len(zip) > 0 Then Capturi.ArataInExplorer zip
    Exit Sub

TrateazaEroareTichetLista:
    tichetProb = IIf(Len(mTichet) > 0, mTichet, mTichetDinLista)
    If Len(tichetProb) = 0 Then tichetProb = "Tichet #" & idxLista
    If mTichetInchis Then
        ' v3.79: tichetul e deja inchis cu facturile; eroarea e dupa inchidere (de ex. intoarcerea la SAP Easy Access):
        ' se numara rezolvat, fara DE VERIFICAT si fara OPRIT
        Jurnal.Scrie pas, "LISTA TICHETE - tichetul " & tichetProb & " e deja inchis (Resolved); eroare dupa inchidere: " & descr
        If Not tichetNumarat Then reusiteLista = reusiteLista + 1
        tichetNumarat = True
        If AsiguraEasyAccessDacaSapDeschis(mSapActivat, documentCreat) Then
            On Error Resume Next
            If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
            On Error GoTo Eroare
            GoTo ContinuaLista
        End If
        GoTo OprireRulare
    End If
    motivProb = BrowserLogica.MotivScurtTichet(descr)
    If Not mCuPoze Then CutieNeagra.Captura "PROBLEMA la " & pas & ": " & descr      ' v4.02: ecranul, inainte de Easy Access
    Jurnal.Scrie pas, "LISTA TICHETE - PROBLEMA la " & tichetProb & ": " & descr
    ScrieDiagnosticOprire pas, descr, nrErr, srcErr, documentCreat, (idxLista + bazaLista) & "/" & (totalLista + bazaLista), tichetProb
    If Not mCuPoze Then cutie = CutieNeagra.Salveaza("PROBLEMA la " & pas & ": " & descr, tichetProb, FoaiePasiCutie())
    nProblemeLista = nProblemeLista + 1
    problemeLista = problemeLista & IIf(Len(problemeLista) > 0, vbCrLf, "") & "  - " & tichetProb & ": " & motivProb
    If AsiguraEasyAccessDacaSapDeschis(mSapActivat, documentCreat) Then
        On Error Resume Next
        If Not mFoaiePasi Is Nothing Then EditorPasi.StareRulareInceput mFoaiePasi
        On Error GoTo Eroare
        If documentCreat Then ScrieRezultatSigur "DE VERIFICAT", pas & ": " & descr
        GoTo ContinuaLista
    End If
    dejaNumarat = True                          ' tichetul e deja in problemeLista (pentru Continua lista)
    GoTo OprireRulare

Eroare:
    nrErr = Err.Number
    srcErr = Err.Source
    descr = Err.Description
    If mModLista And Not intreTichete And Not EsteOprireUtilizator(nrErr, descr) And Not BrowserLogica.OpresteListaLaEroare(srcErr, descr) Then Resume TrateazaEroareTichetLista
OprireRulare:
    tichetProb = IIf(Len(mTichet) > 0, mTichet, mTichetDinLista)       ' inainte sa se goleasca mTichetDinLista
    If mSentry Then mRezultatSentry = "OPRIT: " & descr                ' v3.81: Sentry trece pe pauza
    ' v3.79: oprire in pauza dintre tichete sau dupa inchiderea tichetului: tichetul e terminat, nu se mai atinge
    dupaInchidere = (intreTichete Or mTichetInchis)
    If mTichetInchis And raportLista And idxLista > 0 And Not tichetNumarat Then
        reusiteLista = reusiteLista + 1
        tichetNumarat = True
    End If
    mRuleaza = False
    Energie.StopRulare                              ' v4.01
    SapServer.StopRulare                            ' v4.03
    mModLista = False
    mListaOpen = False
    mTichetDinLista = ""
    If tStart > 0 Then descr = descr & " (dupa " & Durata(Cronometru() - tStart) & " de rulare)"
    If mCuPoze Then
        PozaPas "OPRIT: " & descr, False                    ' ecranul exact la oprire, inainte de Excel
    ElseIf Not intreTichete Then
        CutieNeagra.Captura "OPRIT la " & pas & ": " & descr  ' v4.02: la fel, in cutia neagra
    End If
    ScrieLente pas
    If mRandPas > 0 And Not intreTichete Then EditorPasi.StareRularePas mFoaiePasi, mRandPas, EditorPasi.RULARE_OPRIT    ' ramane rosu pana la rularea urmatoare
    Jurnal.Scrie pas, "OPRIT: " & descr
    If intreTichete Then
        Jurnal.Scrie "Flux", "LISTA TICHETE oprita intre tichete: tichetul " & tichetProb & " s-a terminat; nu scriu DE VERIFICAT / OPRIT"
    ElseIf mTichetInchis Then
        Jurnal.Scrie pas, "tichetul " & tichetProb & " era deja inchis (Resolved) cu facturile: oprirea e dupa inchidere; nu scriu DE VERIFICAT / OPRIT"
        ScrieDiagnosticOprire pas, descr, nrErr, srcErr, documentCreat, _
                              IIf(raportLista And idxLista > 0, (idxLista + bazaLista) & "/" & (totalLista + bazaLista), ""), tichetProb, True
    Else
        If documentCreat Then ScrieRezultatSigur "DE VERIFICAT", pas & ": " & descr
        ScrieDiagnosticOprire pas, descr, nrErr, srcErr, documentCreat, _
                              IIf(raportLista And idxLista > 0, (idxLista + bazaLista) & "/" & (totalLista + bazaLista), ""), tichetProb
    End If
    ' v4.02: cutia neagra (ultimele ecrane + Log-ul tichetului, zip); nu dupa un tichet terminat
    cutie = ""
    If Not dupaInchidere And Not mCuPoze Then cutie = CutieNeagra.Salveaza("OPRIT la " & pas & ": " & descr, tichetProb, FoaiePasiCutie())
    CutieNeagra.Elibereaza
    textAmanate = InchideAmanateLaOprire(nProblemeLista, problemeLista)   ' v4.05: facturi facute, tichete neinchise
    ' v3.77: lista oprita la un tichet: Panou > "Continua lista" sare peste el si continua cu tichetele ramase
    ' v3.79: dupa un tichet terminat (inchis) nu e nimic de sarit: lista continua cu urmatorul tichet
    ramase = ""
    If raportLista And idxLista > 0 Then ramase = BrowserLogica.TicheteDupa(Join(coada, ", "), idxLista)
    If Len(ramase) > 0 Then
        If dupaInchidere Then
            PastreazaListaOprita "", ramase, bazaLista + idxLista, reusiteLista, nProblemeLista, problemeLista, _
                                 aprobariLista, "", False
        Else
            PastreazaListaOprita tichetProb, ramase, bazaLista + idxLista, reusiteLista, nProblemeLista, problemeLista, _
                                 aprobariLista, "  - " & tichetProb & ": oprit la " & pas & ": " & BrowserLogica.MotivScurtTichet(descr), _
                                 dejaNumarat
        End If
    End If
    zip = TerminaPoze("OPRIT la " & pas & ": " & descr)
    TerminaPasCuPas
    ' o fereastra neasteptata sau un ecran care n-a venit, la un pas: se poate invata diferenta
    invata = ((nrErr = ERR_TIMEOUT Or nrErr = ERR_FEREASTRA) And mPasCurent > 0 And Not Inregistrare.InRulare And Not pasiExtinsi _
              And Not dupaInchidere)
    If intreTichete Then
        Interfata.StareFinala "Lista oprita intre tichete (" & tichetProb & " terminat).", True, nrPas
    Else
        Interfata.StareFinala "Oprit la " & pas & ": " & descr, False, nrPas
    End If
    Foi.ActualizeazaRezumatSigur
    Interfata.ActualizeazaSigur
    AduExcelInFata
    mesajOprire = IIf(intreTichete, "Lista oprita intre tichete, dupa " & tichetProb & ".", "Robot oprit la: " & pas) & _
           vbCrLf & vbCrLf & descr & vbCrLf & vbCrLf & _
           IIf(dupaInchidere, "Tichetul " & tichetProb & " e terminat si inchis (Resolved) cu facturile: la el nu e nimic de verificat.", _
           IIf(documentCreat, "ATENTIE: s-au creat deja documente in aceasta rulare. Verifica manual in SAP inainte de orice reluare.", _
                              "Pana aici nu s-a trecut de niciun pas care creeaza documente.")) & _
           IIf(raportLista And (reusiteLista > 0 Or nProblemeLista > 0 Or Len(aprobariLista) > 0), _
               vbCrLf & vbCrLf & "Pana aici din lista (" & reusiteLista & " rezolvate, " & nProblemeLista & " cu probleme):" & _
               IIf(Len(problemeLista) > 0, vbCrLf & problemeLista, "") & _
               IIf(Len(aprobariLista) > 0, vbCrLf & "Necesita aprobare (tichet -> comanda):" & vbCrLf & aprobariLista, ""), "")
    If Len(ramase) > 0 And dupaInchidere Then
        mesajOprire = mesajOprire & vbCrLf & vbCrLf & "In lista mai sunt " & BrowserLogica.NumarTicheteInLista(ramase) & _
                      " tichete (" & Left$(ramase, 120) & "). Ca sa continui cu ele: Panou > Continua lista."
    ElseIf Len(ramase) > 0 Then
        mesajOprire = mesajOprire & vbCrLf & vbCrLf & "In lista mai sunt " & BrowserLogica.NumarTicheteInLista(ramase) & _
                      " tichete (" & Left$(ramase, 120) & "). Ca sa sari peste tichetul acesta si sa continui cu ele: " & _
                      "Panou > Continua lista. Detaliile opririi sunt in Log (DIAGNOSTIC) si in Rezultate (OPRIT)."
    End If
    If Len(textAmanate) > 0 Then mesajOprire = mesajOprire & vbCrLf & vbCrLf & textAmanate
    If Len(cutie) > 0 Then
        mesajOprire = mesajOprire & vbCrLf & vbCrLf & "Cutia neagra (ultimele ecrane si Log-ul tichetului), de trimis in " & _
                      "conversatie: " & cutie & vbCrLf & "O gasesti si in Panou > ... > Cutia neagra (ultima)."
    End If
    If raportLista And Not mSentry And Not EsteOprireUtilizator(nrErr, descr) Then
        ' v4.01: lista oprita (nu de tine): Excel clipeste si (Config NotificareMail) un mail catre tine, inainte de fereastra de oprire
        Notificari.Anunta "Robot SAP: lista oprita la " & IIf(intreTichete, "pauza dintre tichete", pas) & _
                          IIf(Len(tichetProb) > 0, " (" & tichetProb & ")", ""), mesajOprire
    End If
    raspuns = MsgBox(mesajOprire & _
           IIf(Len(zip) > 0, vbCrLf & vbCrLf & "Pozele rularii, pana aici:" & vbCrLf & zip, "") & _
           IIf(invata, vbCrLf & vbCrLf & "INVATA DIFERENTA? Da = faci tu de mana, in SAP, ce trebuia facut aici " & _
                       "(de ex. inchizi fereastra noua); robotul inregistreaza, cu poze, si iti propune pasii de adaugat " & _
                       "inainte de pasul " & mPasCurent & ". Nu = inchid.", ""), _
           IIf(invata, vbYesNo + vbDefaultButton2, vbOKOnly) + vbExclamation + vbSystemModal, "Robot SAP")
    If invata And raspuns = vbYes Then
        CereDiferenta descr, IIf(Len(zip) > 0, mDosarPoze, "")
    ElseIf Len(zip) > 0 Then
        Capturi.ArataInExplorer zip
    End If
End Sub

' ---------------------------------------------------------------------
'  Pas cu pas
' ---------------------------------------------------------------------
' Pasi la 5 s: inainte de fiecare pas, DebugPauzaSec secunde, cu numaratoarea scrisa pe buton.
' Click pe buton = pauza / continua; OPRESTE sau tasta Pause opresc.
Private Sub AsteaptaUrmatorulPas(ByVal k As Long, ByVal total As Long, ByVal nrPas As Long, ByVal act As String, _
                                 ByVal valoare As String, ByVal fer As String, ByVal titlu As String)
    Dim ramas As Double, t0 As Double, acum As Double
    Dim afisat As Long, n As Long

    ramas = Val(Setari.CfgOptional("DebugPauzaSec", "5"))
    If ramas < 0 Then ramas = 0
    Interfata.Stare "PASI LA " & ramas & " S - urmeaza pasul " & nrPas & " (" & k & " din " & total & "): " & act & "  " & _
                    Left$(Trim$(valoare), 50) & IIf(Len(titlu) > 0, "   [" & fer & ": " & titlu & "]", "") & _
                    ".   Click pe buton = pauza; OPRESTE sau tasta Pause = stop."
    afisat = -1
    t0 = Cronometru()
    Do While ramas > 0 Or mPauza
        Tastatura.VerificaOprire
        acum = Cronometru()
        If Not mPauza Then ramas = ramas - (acum - t0)
        t0 = acum
        If mPasCerut Then
            mPasCerut = False
            mPauza = Not mPauza
            afisat = -1
        End If
        If mPauza Then
            If afisat <> -2 Then
                Interfata.NumaratoarePasCuPas nrPas, 0, True
                afisat = -2
            End If
        Else
            n = -Int(-ramas)                    ' secunde ramase, rotunjit in sus
            If n < 1 Then Exit Do
            If n <> afisat Then
                Interfata.NumaratoarePasCuPas nrPas, n, False
                afisat = n
            End If
        End If
        DoEvents
        Sleep 50
    Loop
    Interfata.NumaratoarePasCuPas nrPas, 0, False
End Sub

' Sfarsitul rularii cu pasi la 5 s: butonul revine la eticheta lui.
Private Sub TerminaPasCuPas()
    On Error Resume Next
    If mPasCuPas Then Interfata.EtichetaPasCuPas False
    mPasCuPas = False
    mPasCerut = False
    mPauza = False
End Sub

' "Invata diferenta": inregistrarea porneste dupa ce se inchide mesajul de oprire
' (Application.OnTime), cu pasul la care s-a oprit robotul.
Private Sub CereDiferenta(ByVal eroare As String, ByVal dosarRulare As String)
    On Error GoTo Esec
    Inregistrare.PregatesteDiferenta mSistem, mPasCurent, mBlocCurent, mFerCurent, mTitluCurent, eroare, dosarRulare
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!Inregistrare.PornesteDiferentaAmanata"
    Exit Sub
Esec:
    MsgBox "Nu am putut porni inregistrarea diferentei: " & Err.Description & vbCrLf & _
           "O poti porni de mana: Panou > Invata sistem nou.", vbExclamation, "Robot SAP"
End Sub

' ---------------------------------------------------------------------
'  Rulare cu poze: o poza a ecranului SAP (cu popup-ul, daca e unul) dupa
'  fiecare pas, in <Downloads>\Robot SAP rulari\<data_ora>, si o arhiva
'  .zip cu pozele, rulare.txt (pas -> poza, ce era in fata, rezultat),
'  Log-ul rularii si pasii. Erorile de aici nu opresc robotul.
' ---------------------------------------------------------------------
Private Sub PornestePoze(ByVal cale As String, ByVal dryRun As Boolean, ByVal sarite As String)
    Dim ws As Worksheet

    On Error GoTo Esec
    mCuPoze = False
    mDosarPoze = Fisier.DosarDownloads() & "\Robot SAP rulari\" & Format$(Now, "yyyy-mm-dd_hhnnss")
    If Not Capturi.Initializeaza(mDosarPoze) Then GoTo Esec
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
    mRandLog = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    mTStartPoze = Cronometru()
    mRaport = "Robot SAP - rulare cu poze" & vbCrLf & _
              "Sistem: " & IIf(mSistemDupaFormular, "dupa formularul din tichet", mSistem) & vbCrLf & _
              "Mod: " & IIf(dryRun, "Test (se opreste inainte de pasii care creeaza documente)", "Real") & vbCrLf & _
              "Fisier: " & IIf(mDescarcare, "(descarcat din tichet in rulare)", cale) & vbCrLf & _
              "Pornit: " & Format$(Now, "dd.mm.yyyy hh:nn:ss") & vbCrLf & _
              IIf(Len(sarite) > 0, "Blocuri sarite: " & sarite & vbCrLf, "") & vbCrLf & _
              "Nr" & vbTab & "Pas" & vbTab & "Bloc" & vbTab & "Fereastra" & vbTab & "Titlu contine" & vbTab & "Actiune" & vbTab & _
              "Valoare" & vbTab & "Timp (s)" & vbTab & "In fata dupa pas" & vbTab & "Poza" & vbTab & "Rezultat" & vbCrLf
    mCuPoze = True
    Jurnal.Scrie "Flux", "Rulare cu poze: " & mDosarPoze
    Exit Sub
Esec:
    mCuPoze = False
    Jurnal.Scrie "Flux", "Rulare cu poze: nu pot salva pozele in " & mDosarPoze & "; rulez fara poze"
End Sub

' Poza dupa pasul in lucru (sau la oprire) si randul lui in raport.
Private Sub PozaPas(ByVal rezultat As String, ByVal asteapta As Boolean)
    Dim h As LongPtr
    Dim f As String
    Dim t0 As Double

    On Error Resume Next
    If asteapta Then
        t0 = Cronometru()
        Do While Cronometru() - t0 < PAUZA_POZA_SEC
            PompaMesaje
            Sleep 30
        Loop
    End If
    h = GetForegroundWindow()
    ' Excel in fata (de ex. ai apasat OPRESTE): fara poza, doar randul din raport
    If ClasaFereastra(h) <> "XLMAIN" Then f = Capturi.Salveaza(h, Format$(mKCurent, "000") & "_pas" & mPasCurent & "_" & mActCurent)
    mRaport = mRaport & mKCurent & vbTab & mPasCurent & vbTab & UnRand(mBlocCurent) & vbTab & mFerCurent & vbTab & _
              UnRand(mTitluCurent) & vbTab & mActCurent & vbTab & UnRand(mValCurent) & vbTab & _
              Format$(Cronometru() - mTStartPoze, "0.0") & vbTab & UnRand(DescrieFereastra(h)) & vbTab & f & vbTab & _
              UnRand(rezultat) & vbCrLf
End Sub

' Sfarsitul rularii cu poze: raportul, Log-ul rularii, pasii si arhiva. "" = nu a fost cu poze.
Private Function TerminaPoze(ByVal sfarsit As String) As String
    On Error GoTo Gata
    If Not mCuPoze Then Exit Function
    mCuPoze = False
    TerminaPoze = mDosarPoze
    mRaport = mRaport & vbCrLf & UnRand(sfarsit) & vbCrLf
    Capturi.ScrieText mDosarPoze & "\rulare.txt", mRaport
    Capturi.ExportaFoaieDeLa Foi.FOAIE_LOG, mDosarPoze & "\log.txt", Foi.RAND_CAP_LOG, mRandLog
    Capturi.ExportaFoaieDeLa Setari.NumeFoaiePasi(mSistem), mDosarPoze & "\pasi.txt", 0, 1
    Capturi.Inchide
    Application.StatusBar = "Robot SAP: fac arhiva cu pozele rularii..."
    TerminaPoze = Capturi.Arhiveaza(mDosarPoze, False)
    Application.StatusBar = False
    If Len(TerminaPoze) = 0 Then TerminaPoze = mDosarPoze
    Exit Function
Gata:
    Application.StatusBar = False
    Capturi.Inchide
End Function

Private Function UnRand(ByVal s As String) As String
    UnRand = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
End Function

' ---------------------------------------------------------------------
'  Tichete si alte pagini din browser (pasi WEB) si fisierul descarcat
' ---------------------------------------------------------------------
' Pasii sistemului descarca singuri fisierul de intrare (un pas ASTEAPTA_FISIER care ruleaza)?
Private Function SistemCuDescarcare(ByVal profil As String, ByVal sarite As String, _
                                    Optional ByVal pentruListaOpen As Boolean = False) As Boolean
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long
    Dim deschideTichet As Boolean

    On Error GoTo Gata
    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Exit Function
    v = EditorPasi.CitestePasi(ws)
    For r = 1 To UBound(v, 1)
        If DeRulat(v, r, sarite) Then
            Select Case UCase$(Trim$(CStr(v(r, P_ACT))))
                Case "TICHET_DESCHIDE"
                    deschideTichet = True
                Case "ASTEAPTA_FISIER"
                    SistemCuDescarcare = (deschideTichet Or Not pentruListaOpen)
                    Exit Function
            End Select
        End If
    Next r
Gata:
End Function

' Primul pas care ruleaza e intr-o pagina din browser (Fereastra WEB)?
Private Function PrimulPasWeb(ByRef v As Variant, ByVal sarite As String) As Boolean
    Dim r As Long

    For r = 1 To UBound(v, 1)
        If DeRulat(v, r, sarite) Then
            ' WEB sau TICHET_DESCHIDE: rularea incepe la tichet, SAP se deschide dupa formular
            PrimulPasWeb = BrowserLogica.IncepeInBrowser(CStr(v(r, P_FER)), CStr(v(r, P_ACT)))
            Exit Function
        End If
    Next r
End Function

' Pasii WEB: browserul (WebClase) cu pagina pasului (Titlu contine), adus in fata daca nu e deja.
Private Sub ActiveazaBrowser(ByVal titlu As String)
    Dim clase As String
    Dim f As LongPtr, h As LongPtr, tinta As LongPtr
    Dim t0 As Double

    clase = ClaseFereastra("WEB")
    f = GetForegroundWindow()
    If f <> 0 Then
        If Potriveste(ClasaFereastra(f), clase, True) Then
            If Potriveste(TitluFereastra(f), titlu, False) Then Exit Sub
            ' bara de cautare (Ctrl+F) e o fereastra separata a browserului, fara titlu: daca o
            ' aduc in fata pagina, bara pierde tastele (de ex. AFC s-ar scrie in pagina)
            If Len(TitluFereastra(f)) = 0 Then
                h = FereastraWeb(clase, titlu)
                If h <> 0 Then
                    If SapNavigare.InFata(h) Then Exit Sub
                End If
            End If
        End If
    End If
    h = FereastraWeb(clase, titlu)
    If h = 0 Then
        Err.Raise ERR_FEREASTRA, "Flux", "Nu gasesc in browser pagina cu '" & titlu & "' in titlu. Deschide-o in Edge " & _
                  "(de ex. lista de tichete, pagina List) si porneste din nou."
    End If
    If IsIconic(h) <> 0 Then ShowWindow h, SW_RESTORE
    tinta = h
    ' pas cu pas: Excel a luat focusul; bara de cautare deschisa de pasul de dinainte revine in fata
    If mPasCuPas And mUltimaWeb <> 0 And mUltimaWeb <> h Then
        If IsWindowVisible(mUltimaWeb) <> 0 And Len(TitluFereastra(mUltimaWeb)) = 0 Then
            If SapNavigare.AcelasiProces(mUltimaWeb, h) Then tinta = mUltimaWeb
        End If
    End If
    SapNavigare.ForteazaPrimPlan tinta
    t0 = Cronometru()
    Do While GetForegroundWindow() <> tinta And Not SapNavigare.InFata(h)
        Tastatura.VerificaOprire
        If Cronometru() - t0 > 5 Then
            Err.Raise ERR_FEREASTRA, "Flux", "Nu am putut aduce browserul in prim-plan. Acum este: " & DescrieFereastra(GetForegroundWindow())
        End If
        PompaMesaje
        Sleep 50
    Loop
End Sub

' Prima fereastra vizibila de browser (clasele date) cu titlul potrivit. 0 = niciuna.
Private Function FereastraWeb(ByVal clase As String, ByVal titlu As String) As LongPtr
    Dim parti() As String
    Dim i As Long
    Dim c As String
    Dim h As LongPtr

    parti = Split(clase, "|")
    For i = LBound(parti) To UBound(parti)
        c = Trim$(parti(i))
        h = 0
        Do
            h = FindWindowExW(0, h, StrPtr(c), 0)
            If h = 0 Then Exit Do
            If IsWindowVisible(h) <> 0 Then
                If Len(TitluFereastra(h)) > 0 And Potriveste(TitluFereastra(h), titlu, False) Then
                    FereastraWeb = h
                    Exit Function
                End If
            End If
        Loop
    Next i
End Function

' CITESTE TICHET: numarul tichetului din titlul paginii (de ex. "AFC0002639 | ..."). Nu opreste
' robotul daca nu-l gaseste: e pentru Rezultate si {TICHET}.
Private Sub CitesteTichet(ByVal h As LongPtr, ByVal pas As String)
    Dim titlu As String, nr As String

    titlu = TitluFereastra(h)
    nr = NumarTichet(titlu)
    If Len(nr) = 0 Then
        Jurnal.Scrie pas, "nu am gasit numarul tichetului in titlul paginii: " & titlu & ". Merg mai departe."
        Exit Sub
    End If
    mTichet = nr
    Jurnal.Scrie pas, "tichetul " & nr
End Sub

' TICHET_DESCHIDE: Edge-ul robotului, tichetul din coada, tichetul ales in Panou sau primul Open, pagina lui si
' formularul din Primary Attachment in Downloads (il ia pasul ASTEAPTA_FISIER de dupa).
Private Sub DeschideTichet(ByVal pas As String)
    Dim sysId As String, numar As String, atasament As String, ales As String, numere As String

    ales = mTichetDinLista
    If Len(ales) = 0 Then ales = BrowserLogica.PrimulTichetDinLista(Setari.CfgOptional("TichetAles", ""))
    If Len(ales) = 0 Then ales = Tichete.TichetAlesConfig()
    If Len(ales) > 0 Then
        Interfata.Stare "Tichete: Edge-ul robotului si tichetul ales " & ales & "..."
        Browser.Porneste
        If Not Tichete.TichetDupaNumar(ales, sysId, numar, atasament, mListaOpen) Then
            If mListaOpen Then Err.Raise ERR_OPRIRE, "Flux", Tichete.Rezumat()
            Err.Raise ERR_OPRIRE, "Flux", "Nu gasesc tichetul " & ales & " in ServiceNow."
        End If
    Else
        Interfata.Stare "Tichete: Edge-ul robotului si primul tichet..."
        Browser.Porneste
        If Not Tichete.PrimulTichet(sysId, numar, atasament) Then
            Err.Raise ERR_OPRIRE, "Flux", "Nu ai niciun tichet Open in ServiceNow."
        End If
    End If
    mTichet = numar
    mTichetSysId = sysId
    mTichetTitlu = Tichete.UltimulTitlu()
    mTichetStare = Tichete.UltimaStare()
    mTichetInternalUser = Tichete.UltimulInternalUser()
    Jurnal.Scrie pas, "tichetul " & numar & IIf(Len(mTichetStare) > 0, " (stare " & mTichetStare & ")", "") & _
                      IIf(Len(mTichetInternalUser) > 0, " | Internal User " & mTichetInternalUser, "")
    ' v3.78: rezolvat si redeschis de solicitant -> nu il ating (fara formular, fara SAP, fara scrieri)
    If BrowserLogica.TichetRedeschis(Tichete.UltimaStareCod(), Tichete.UltimaRezolvare()) Then
        Jurnal.Scrie pas, "tichetul " & numar & " (rezolvat: " & Tichete.UltimaRezolvare() & "): " & BrowserLogica.MESAJ_REDESCHIS
        Err.Raise ERR_OPRIRE, "Flux", BrowserLogica.MESAJ_REDESCHIS
    End If
    ' v3.79: tichetul are deja Sales Order / Invoice / Credit Note Numbers (de ex. Awaiting Info, apoi redeschis): nu il ating
    numere = Tichete.NumereDejaPeTichet(sysId)
    If Len(numere) > 0 Then
        Jurnal.Scrie pas, BrowserLogica.MesajNumerePeTichet(numar, numere)
        Err.Raise ERR_OPRIRE, "Flux", BrowserLogica.MesajNumerePeTichet(numar, numere)
    End If
    If Not BrowserLogica.StareTichetOpen(Tichete.UltimaStareCod()) Then
        If AprobareInAsteptare(numar, pas) Then Exit Sub    ' v3.78: asteapta aprobarea: se sare fara intrebare
        ConfirmaStareTichet numar, pas
    End If
    Tichete.ArataTichet sysId
    mPornire = Now
    mFormularTichet = Tichete.DescarcaFormular(atasament, numar)
    mIcAtasPrimar = LCase$(atasament)           ' v3.85: celelalte formulare intercompany se descarca dupa recunoastere
    mSapActivat = False                         ' Edge poate fi in fata: SAP se aduce din nou
End Sub

' TICHET_INCHIDE {FACTURI}: tichetul deschis de TICHET_DESCHIDE devine Resolved, cu facturile citite.
' In Test nu scrie nimic; in Real cere confirmare (Config ConfirmaTichet).
Private Sub InchideTichetul(ByVal valoare As String, ByVal pas As String)
    Dim facturi As String, dosar As String
    Dim spares As Boolean

    If Len(mTichetSysId) = 0 And (mDeLa = 0 Or Len(mTichet) = 0) Then
        Jurnal.Scrie pas, "niciun tichet deschis in aceasta rulare (TICHET_DESCHIDE)" & _
                          IIf(mDeLa > 0, " si niciun tichet in Rezultate pentru fisier", "") & ": nu inchid nimic"
        Exit Sub
    End If
    facturi = Rezolva(valoare)
    VerificaContinuareIc pas                            ' v3.85: tichet intercompany cu mai multe formulare
    If mIcNr > 1 Then VerificaFacturiIc                 ' v3.85: fiecare formular are factura lui
    If Len(mTichetSysId) = 0 And Not mDryRun Then
        ' continuare: tichetul vine din Rezultate, doar cu numarul; il caut in ServiceNow
        Interfata.Stare "Tichete: caut tichetul " & mTichet & "..."
        Browser.Porneste
        mTichetSysId = Tichete.SysIdDupaNumar(mTichet)
    End If
    If mDryRun Then
        Jurnal.Scrie pas, "Test: as inchide tichetul " & mTichet & " cu: " & Replace(BrowserLogica.FacturiPeRanduri(facturi), vbLf, ", ")
        Exit Sub
    End If
    If Setari.CfgBoolOptional("ConfirmaTichet", True) Then
        AduExcelInFata
        If MsgBox("Inchid tichetul " & mTichet & " (Resolved, Solved) cu facturile:" & vbCrLf & _
                  BrowserLogica.FacturiPeRanduri(facturi) & vbCrLf & vbCrLf & "Continui?", _
                  vbYesNo + vbDefaultButton2 + vbQuestion + vbSystemModal, "Robot SAP") <> vbYes Then
            Err.Raise ERR_OPRIRE, "Flux", "Oprit de utilizator inainte de inchiderea tichetului " & mTichet & "."
        End If
    End If
    spares = EsteSparesEp1(mSistem)                    ' v3.54: atasare / share doar la Spares pe EP1
    If spares Then
        ' v3.48: factura si binder-ul final atasate inainte de Propose Solution
        dosar = DosarTichetRulare()
        If mIcNr > 1 Then
            Ep1.AtaseazaPdfuri mTichetSysId, mTichet, facturi, dosar, pas      ' v3.85: fiecare factura + binder-ul
        Else
            Ep1.AtaseazaPdfuri mTichetSysId, mTichet, PrimaFactura(facturi), dosar, pas
        End If
    End If
    Tichete.InchideTichet mTichetSysId, mTichet, facturi
    mTichetInchis = True                                 ' v3.79: o oprire de acum nu mai marcheaza tichetul OPRIT / DE VERIFICAT
    ScrieRezultatSigur "TICHET INCHIS", mTichet          ' "Continua de la pasul" nu-l mai inchide o data
    If StrComp(BrowserLogica.PrimulTichetDinLista(Setari.CfgOptional("TichetAles", "")), mTichet, vbTextCompare) = 0 Or _
       StrComp(Tichete.TichetAlesConfig(), mTichet, vbTextCompare) = 0 Then
        Setari.CfgSet "TichetAles", BrowserLogica.RestTicheteDinLista(Setari.CfgOptional("TichetAles", ""), mTichet)
        Jurnal.Scrie pas, "tichetul ales " & mTichet & " a fost procesat"
    End If
    Jurnal.Scrie pas, "tichetul " & mTichet & " inchis (Resolved)"
    If spares Then Ep1.CopiazaPeShare dosar, pas         ' v3.48: dosarul tichetului pe share (Config DosarShareSpares)
    Browser.Deschide Browser.Adresa() & "/now/cwf/agent/home"
    mSapActivat = False
End Sub

' Formularul Spares sau Chargeable si sistemul EP1: doar atunci robotul lucreaza cu atasamentele tichetului
' (binder, atasare PDF, share).
Private Function EsteSparesEp1(ByVal sistem As String) As Boolean
    EsteSparesEp1 = (Binder.EsteSablonEp1(Sabloane.SablonCurent()) And _
                     StrComp(sistem, Binder.SISTEM_SPARES, vbTextCompare) = 0)
End Function

' v3.85: intercompany cu mai multe formulare: fiecare are factura lui, altfel tichetul nu se inchide.
Private Sub VerificaFacturiIc()
    Dim i As Long
    Dim lipsa As String

    For i = 1 To mIcNr
        If Len(mIcFactura(i)) = 0 Then lipsa = lipsa & IIf(Len(lipsa) > 0, ", ", "") & mIcNume(i)
    Next i
    If Len(lipsa) > 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & ": formularele " & lipsa & " nu au inca factura (lipseste pasul " & _
                  "FORMULAR_URMATOR dupa FACTURA_MAIL?). Nu inchid tichetul; facturile de pana acum: " & _
                  IIf(Len(mFacturi) > 0, Replace(mFacturi, vbCrLf, ", "), "niciuna") & "."
    End If
End Sub

' EP1: primul numar dintre facturile citite (EP1 face un singur document pe tichet; intercompany: al formularului principal).
Private Function PrimaFactura(ByVal facturi As String) As String
    Dim p() As String

    p = Split(BrowserLogica.FacturiPeRanduri(facturi) & vbLf, vbLf)
    PrimaFactura = Trim$(p(0))
End Function

' EP1: dosarul tichetului (al binder-ului); daca binder-ul n-a mers sau e oprit (BinderSpares = NU), il face acum:
' factura e deja creata, iar PDF-ul ei trebuie sa aiba unde sta. "" fara tichet.
Private Function DosarTichetRulare() As String
    Dim d As String

    If Len(mTichet) = 0 Then Exit Function
    d = Binder.DosarTichet(mTichet, mTichetTitlu)
    If Len(d) = 0 Then
        d = Binder.DosarSpares() & "\" & BinderLogica.NumeDosar(mTichet, mTichetTitlu)
        Binder.FaDosar d
        Jurnal.Scrie "Binder", "BINDER: dosarul tichetului nu exista (binder oprit sau nereusit): l-am facut acum, " & d
    End If
    DosarTichetRulare = d
End Function

' CREDIT_LIMIT: tichetul deschis pe Awaiting Info, cu comentariul dat. Nu ridica erori: intoarce ce s-a
' intamplat (textul ajunge in mesajul de oprire); ServiceNow care ignora starea -> tichetul se muta de mana.
Private Function AwaitingInfoSigur(ByVal comentariu As String, ByVal pas As String) As String
    Dim st As String

    If Len(mTichetSysId) = 0 Then
        AwaitingInfoSigur = "Niciun tichet deschis in aceasta rulare: pune tichetul " & mTichet & " pe Awaiting Info de mana."
        Exit Function
    End If
    On Error GoTo Esec
    st = Tichete.AwaitingInfo(mTichetSysId, mTichet, comentariu)
    If st = "18" Then
        AwaitingInfoSigur = "Tichetul e acum Awaiting Info, cu comentariul '" & comentariu & "'."
    Else
        AwaitingInfoSigur = "Comentariul s-a scris, dar ServiceNow nu a primit starea prin API (State " & st & _
                            "): muta tichetul pe Awaiting Info de mana."
    End If
    Exit Function
Esec:
    AwaitingInfoSigur = "Tichetul NU s-a putut muta pe Awaiting Info (" & Err.Description & "): fa-o de mana, cu comentariul '" & _
                        comentariu & "'."
    Jurnal.Scrie pas, AwaitingInfoSigur
End Function

' Primul cuvant de forma litere (cel putin 2) + cifre (cel putin 5): AFC0002639, INC0012345.
Private Function NumarTichet(ByVal titlu As String) As String
    Dim i As Long
    Dim ch As String, cuvant As String

    titlu = titlu & " "
    For i = 1 To Len(titlu)
        ch = Mid$(titlu, i, 1)
        If ch Like "[A-Za-z0-9]" Then
            cuvant = cuvant & ch
        Else
            If EsteNumarTichet(cuvant) Then
                NumarTichet = cuvant
                Exit Function
            End If
            cuvant = ""
        End If
    Next i
End Function

Private Function EsteNumarTichet(ByVal cuvant As String) As Boolean
    Dim i As Long, nLitere As Long, nCifre As Long
    Dim ch As String

    For i = 1 To Len(cuvant)
        ch = Mid$(cuvant, i, 1)
        If ch Like "[A-Za-z]" Then
            If nCifre > 0 Then Exit Function
            nLitere = nLitere + 1
        Else
            nCifre = nCifre + 1
        End If
    Next i
    EsteNumarTichet = (nLitere >= 2 And nCifre >= 5)
End Function

' ASTEAPTA_FISIER: fisierul descarcat in Downloads dupa pornirea rularii devine fisierul de intrare.
Private Sub AsteaptaFisierDescarcat(ByVal timeoutSec As Double, ByVal pas As String)
    Dim cale As String

    If timeoutSec <= 0 Then timeoutSec = 60
    Interfata.Stare "Astept fisierul descarcat in Downloads (cel mult " & timeoutSec & " s)..."
    If Len(mFormularTichet) > 0 Then
        cale = mFormularTichet
        mFormularTichet = ""
        If Len(Dir$(cale)) = 0 Then Err.Raise ERR_CONFIG, "Flux", "Formularul descarcat lipseste: " & cale
    ElseIf mListaOpen Then
        Err.Raise ERR_CONFIG, "Flux", "Lipseste formularul descarcat pentru tichetul " & mTichetDinLista & "."
    Else
        cale = Fisier.AsteaptaFisierNou(mPornire - TimeSerial(0, 0, IIf(mModLista, 1, 5)), timeoutSec)
    End If
    If Len(cale) = 0 Then
        Err.Raise ERR_TIMEOUT, "Flux", "In " & timeoutSec & " s nu a aparut niciun fisier nou (" & _
                  Setari.CfgOptional("FiltruDownloads", "xlsx;xls;xlsm;csv") & ") in " & Fisier.DosarDownloads() & _
                  ". Descarcarea n-a pornit?"
    End If
    mCale = cale                                   ' CaleFisier ramane goala: fisierul vine din tichet la fiecare rulare
    Jurnal.Scrie pas, "fisier descarcat: " & cale
    Interfata.ActualizeazaSigur                    ' Panou: fisierul nou (reimprospatare)
End Sub

' Dupa ASTEAPTA_FISIER: formularul descarcat alege sistemul SAP. Un formular invatat merge cu
' sistemul lui (foaia Sabloane, coloana Sistem); un fisier care nu e formular invatat, cu
' singurul sistem ai carui pasi nu scriu din formular (de ex. S4, care incarca fisierul).
' Daca e alt sistem decat cel cu care a pornit rularea, continui cu pasii lui, de dupa pasul
' lui ASTEAPTA_FISIER (blocul Tichet e acelasi la toate sistemele). Apoi valorile pasilor se
' verifica inainte de SAP. In rularea reala, un tichet sau fisier deja procesat cere confirmare.
Private Sub FormularDescarcat(ByRef v As Variant, ByRef r As Long, ByRef sarite As String, ByRef total As Long, _
                              ByVal k As Long, ByVal dryRun As Boolean, ByVal pas As String)
    Dim st As String, sistem As String

    Interfata.Stare "Verific formularul descarcat..."
    st = Sabloane.Recunoaste(mCale, True)
    PompaMesaje
    Tastatura.VerificaOprire
    VerificaDejaProcesat dryRun                  ' v3.79: inainte de aprobarea ServiceNow si de binder
    If st = SablonLogica.REC_VARIANTA Then
        ' mass upload (S4, POE): template-ul se incarca intreg, nu se invata; altfel ar citi celule gresite
        If Not Sabloane.VariantaMassUpload() Then Err.Raise ERR_CONFIG, "Flux", Sabloane.MesajVarianta()
        Jurnal.Scrie pas, "template de mass upload ca " & Sabloane.SablonCurent() & " (difera putin, se incarca intreg) -> sistemul " & _
                          Sabloane.SistemCurent()
    End If
    If st = SablonLogica.REC_DA Or st = SablonLogica.REC_VARIANTA Then
        sistem = Sabloane.SistemCurent()
        If Len(sistem) = 0 Then
            Err.Raise ERR_CONFIG, "Flux", "Fisierul descarcat este formularul " & Sabloane.SablonCurent() & _
                      ", dar formularul nu are inca pasi SAP: invata-i (""Invata sistem nou"") si leaga-l de sistem in " & _
                      "foaia Sabloane (coloana Sistem, randul SABLON " & Sabloane.SablonCurent() & ")."
        End If
        If StrComp(sistem, "EP1", vbTextCompare) = 0 And Len(mTichetSysId) > 0 Then
            If Tichete.EsteCreditNote(mTichetSysId) Then
                Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & " e de credit note pe EP1: credit note-ul EP1 (F-27) nu e inca " & _
                          "invatat. Fa-l de mana (si binder-ul)."
            End If
        End If
        Jurnal.Scrie pas, "formular recunoscut: " & Sabloane.SablonCurent() & " -> sistemul " & sistem
        VerificaJackR                              ' v3.73: inainte de binder si de SAP
        ' v3.85: intercompany: Description-ul (clientul, PO-urile) si celelalte formulare ale tichetului, inainte de
        ' aprobare (care poate scrie in tichet), de binder si de SAP
        If Sabloane.EsteIntercompany() And StrComp(sistem, "EP1", vbTextCompare) = 0 Then PregatesteIntercompany pas
        ' v3.97: Contracts Team: Account number din Description-ul tichetului = cel din formular, inainte de aprobare,
        ' binder si SAP
        If Sabloane.EsteContractsTeam() And StrComp(sistem, "EP1", vbTextCompare) = 0 And Len(mTichetSysId) > 0 Then
            VerificaContContractsTeam pas
        End If
        If AprobareServiceNow(sistem, pas) Then Exit Sub    ' v3.78: aprobarea ServiceNow: tichetul se opreste aici
    Else
        ' v3.70: la tichete, un fisier nerecunoscut nu merge la sistemul fara formular (S4, mass upload):
        ' tichetul se sare (in lista) sau rularea se opreste; template-urile S4 / POE sunt recunoscute mai sus
        If SablonLogica.TichetFaraFormular(st, mTichetSysId) Then
            Err.Raise ERR_CONFIG, "Flux", SablonLogica.MesajTichetFaraFormular(mTichet, mCale, Sabloane.MotivNerecunoscut())
        End If
        sistem = mSistem
        If PasiCuFormular(mSistem) Then
            sistem = SistemFaraFormular()
            If Len(sistem) = 0 Then
                Err.Raise ERR_CONFIG, "Flux", "Fisierul descarcat nu este un formular invatat, si nu am un sistem care sa-l ia " & _
                          "ca atare (cu pasi fara {F:...}):" & vbCrLf & mCale & vbCrLf & vbCrLf & _
                          "Invata formularul (Panou > Sablon fisier) si leaga-l de sistemul lui."
            End If
        End If
        Jurnal.Scrie pas, "fisierul nu e un formular invatat -> sistemul " & sistem
    End If
    If Not ProfilExista(sistem) Then
        Err.Raise ERR_CONFIG, "Flux", "Formularul descarcat merge cu pasii sistemului " & sistem & ", dar sistemul nu exista " & _
                  "(foaia Sabloane, coloana Sistem)."
    End If
    If StrComp(sistem, mSistem, vbTextCompare) <> 0 Then
        SchimbaSistem sistem, v, r, sarite, total, k, pas
    ElseIf Setari.ProfilGol() Then                  ' v3.46: acelasi sistem ca primul (de ex. S4), dar Config era gol
        Setari.CfgSet "SistemActiv", sistem
        Setari.InvalideazaCache
    End If
    mSistemDupaFormular = False
    Interfata.ActualizeazaSigur                    ' Panou: sistemul si fisierul descarcat
    ' v3.54: atasamentele tichetului (binder) doar la formularul Spares pe EP1; la S4 / PT / POE doar formularul principal
    If EsteSparesEp1(sistem) And Len(mTichetSysId) > 0 Then
        Ep1.VerificaMediu pas                                   ' v3.79 (I5): Python + pypdf, Outlook, dosarul: inainte de SAP
        Binder.FaBinder mTichet, mTichetTitlu, mTichetSysId, IIf(Sabloane.EsteCererePdf(), mCale, "")
        PompaMesaje
        Tastatura.VerificaOprire
        Interfata.Stare "Verific formularul descarcat..."
    End If
    If PregatestePozitiiPt(v) Then
        total = k + NumarPasiDeRulat(v, sarite, r + 1)
        Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, r + 1), total, k
    End If

    If Not VerificaFormular(v, sarite, r + 1) Then
        Err.Raise ERR_OPRIRE, "Flux", "Oprit: formularul descarcat are randuri pe care pasii nu le scriu."
    End If
    If mIcNr > 0 Then VerificaFormulareIc v, sarite, r, pas     ' v3.85: si celelalte formulare, inainte de SAP
    If Not dryRun Then
        If Len(mTichet) > 0 Then ScrieRezultat "TICHET", mTichet
    End If
End Sub

' =====================================================================
'  Intercompany_EP1 (v3.85): HC Central Charge, fara TVA. Clientul si PO-ul fiecarui formular vin din Description-ul
'  tichetului (randul cu textul din C3). Un tichet poate avea mai multe formulare (Primary / Secondary / Tertiary
'  Attachment): toate se verifica inainte de SAP, fiecare are factura lui (FORMULAR_URMATOR reia F-22), apoi un
'  singur binder si tichetul inchis cu toate facturile.
' =====================================================================
Private Sub ReseteazaIntercompany()
    mIcNr = 0
    mIcIdx = 0
    mIcClient = ""
    mIcDescriere = ""
    mIcAtasPrimar = ""
    mIcRandStart = 0
    mIcSalt = False
    mIcContinuareOk = False
End Sub

' Dupa recunoasterea formularului principal (intercompany, pe EP1): Description-ul, celelalte formulare ale
' tichetului (descarcate si recunoscute), randul fiecaruia din Description (PO-ul) si clientul. Oprire inainte de
' SAP daca nu se potrivesc. La sfarsit formularul principal e din nou cel curent.
Private Sub PregatesteIntercompany(ByVal pas As String)
    Dim lista As String, cale As String, problema As String, c8 As String
    Dim ids() As String, nume() As String, campuri() As String, refs() As String, clienti() As String
    Dim n As Long, i As Long, j As Long, nPo As Long

    mIcNr = 1
    mIcIdx = 1
    ReDim mIcCale(1 To 1): ReDim mIcNume(1 To 1): ReDim mIcRand(1 To 1)
    ReDim mIcPo(1 To 1): ReDim mIcFactura(1 To 1): ReDim refs(1 To 1): ReDim clienti(1 To 1)
    mIcCale(1) = mCale
    mIcNume(1) = Mid$(mCale, InStrRev(mCale, "\") + 1)
    refs(1) = Sabloane.TextCampFormular("SLA Reference")
    clienti(1) = Sabloane.TextCampFormular("Customer Number")
    If Len(mTichetSysId) = 0 Then
        AplicaIntercompany 1                    ' fara tichet: PO-ul si clientul se cer inainte de SAP (VerificaFormular)
        Exit Sub
    End If

    Interfata.Stare "Intercompany: Description-ul si formularele tichetului " & mTichet & "..."
    Tichete.DescriereSiAtasamente mTichetSysId, mIcDescriere, lista
    n = BrowserLogica.AtasamenteFormulare(lista, ids, nume, campuri)
    For i = 1 To n
        If StrComp(ids(i), mIcAtasPrimar, vbTextCompare) = 0 Then
            mIcNume(1) = nume(i)
        Else
            Tastatura.VerificaOprire
            Interfata.Stare "Intercompany: descarc " & nume(i) & "..."
            cale = Tichete.DescarcaFormular(ids(i), mTichet)
            If Sabloane.Recunoaste(cale, True) = SablonLogica.REC_DA And Sabloane.EsteIntercompany() Then
                problema = Sabloane.ProblemaJackR()
                If Len(problema) > 0 Then Err.Raise ERR_CONFIG, "Flux", "Formularul " & nume(i) & " (" & campuri(i) & "): " & problema
                mIcNr = mIcNr + 1
                ReDim Preserve mIcCale(1 To mIcNr): ReDim Preserve mIcNume(1 To mIcNr): ReDim Preserve mIcRand(1 To mIcNr)
                ReDim Preserve mIcPo(1 To mIcNr): ReDim Preserve mIcFactura(1 To mIcNr)
                ReDim Preserve refs(1 To mIcNr): ReDim Preserve clienti(1 To mIcNr)
                mIcCale(mIcNr) = cale
                mIcNume(mIcNr) = nume(i)
                refs(mIcNr) = Sabloane.TextCampFormular("SLA Reference")
                clienti(mIcNr) = Sabloane.TextCampFormular("Customer Number")
                Jurnal.Scrie pas, "formular intercompany " & mIcNr & ": " & nume(i) & " (" & campuri(i) & ")"
            Else
                Jurnal.Scrie pas, "atasamentul " & nume(i) & " (" & campuri(i) & ") nu e un formular intercompany: fara factura (ramane in binder)"
            End If
        End If
    Next i
    If Sabloane.Recunoaste(mCale, True) <> SablonLogica.REC_DA Or Not Sabloane.EsteIntercompany() Then
        Err.Raise ERR_CONFIG, "Flux", "Formularul principal " & mIcNume(1) & " nu mai e recunoscut ca Intercompany_EP1: " & _
                  Sabloane.MotivNerecunoscut()
    End If

    ' fiecare formular cu randul lui din Description (acelasi text ca in C3), niciun rand de doua ori, niciun rand PO fara formular
    nPo = Ep1Logica.RanduriPoDescriere(mIcDescriere)
    For i = 1 To mIcNr
        mIcFactura(i) = ""
        mIcRand(i) = Ep1Logica.RandDescriereIc(mIcDescriere, refs(i))
        mIcPo(i) = Ep1Logica.PoDinRandIc(mIcRand(i))
        If nPo > 0 And Len(mIcPo(i)) = 0 Then
            Err.Raise ERR_CONFIG, "Flux", "Formularul " & mIcNume(i) & ": textul din C3 ('" & Left$(refs(i), 80) & _
                      "') nu se potriveste cu niciun rand PO din Description-ul tichetului " & mTichet & _
                      " (sau se potriveste cu mai multe). Nu stiu PO-ul: fa factura de mana."
        End If
        For j = 1 To i - 1
            If Len(mIcRand(i)) > 0 And StrComp(mIcRand(i), mIcRand(j), vbTextCompare) = 0 Then
                Err.Raise ERR_CONFIG, "Flux", "Formularele " & mIcNume(j) & " si " & mIcNume(i) & " au acelasi rand in " & _
                          "Description ('" & mIcRand(i) & "'): acelasi formular de doua ori? Nu fac facturile; verifica tichetul."
            End If
        Next j
    Next i
    If nPo > mIcNr Then
        Err.Raise ERR_CONFIG, "Flux", "Description-ul tichetului " & mTichet & " are " & nPo & " randuri PO, dar am gasit doar " & _
                  mIcNr & " formulare intercompany (" & ListaFormulareIc() & "). Nu fac facturile; verifica atasamentele tichetului."
    End If

    ' clientul: din Description; un client scris si in formular (C8) trebuie sa fie acelasi
    mIcClient = Ep1Logica.ClientDinDescriere(mIcDescriere)
    For i = 1 To mIcNr
        c8 = Trim$(clienti(i))
        If Len(c8) > 0 Then
            If Len(mIcClient) = 0 Then
                mIcClient = c8
            ElseIf StrComp(FaraZerouri(c8), FaraZerouri(mIcClient), vbTextCompare) <> 0 Then
                Err.Raise ERR_CONFIG, "Flux", "Clientul din Description-ul tichetului (" & mIcClient & ") difera de cel din formularul " & _
                          mIcNume(i) & " (C8: " & c8 & "). Nu stiu pe ce client sa fac factura: verifica tichetul."
            End If
        End If
    Next i
    AplicaIntercompany 1
    Jurnal.Scrie pas, "INTERCOMPANY: " & mIcNr & " formular(e), client " & IIf(Len(mIcClient) > 0, mIcClient, "(il cer inainte de SAP)") & _
                      ": " & ListaFormulareIc()
End Sub

' ContractsTeam_EP1 (v3.97): requesterul scrie uneori Account number in Description-ul tichetului. Fara el ramane
' Account Number din formular (C8). Cu el, trebuie sa fie acelasi ca in C8; altfel (sau cu mai multe conturi) oprire
' inainte de aprobare, binder si SAP: in lista tichetul ramane nerezolvat si robotul trece la urmatorul. C8 fara
' numar: factura se face pe contul din Description.
Private Sub VerificaContContractsTeam(ByVal pas As String)
    Dim descriere As String, lista As String, conturi As String, c8 As String, problema As String, cont As String

    Interfata.Stare "Contracts Team: Account number din Description-ul tichetului " & mTichet & "..."
    Tichete.DescriereSiAtasamente mTichetSysId, descriere, lista
    conturi = Ep1Logica.ConturiDinDescriere(descriere)
    c8 = Trim$(Sabloane.TextCampFormular("Customer Number"))
    problema = Ep1Logica.ProblemaContDescriere(conturi, c8)
    If Len(problema) > 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & ": " & problema & " Nu fac factura: verifica tichetul."
    End If
    If Len(conturi) = 0 Then
        Jurnal.Scrie pas, "CONTRACTS TEAM: Description fara Account number -> contul din formular (C8: " & _
                          IIf(Len(c8) > 0, c8, "gol") & ")"
        Exit Sub
    End If
    cont = Ep1Logica.ContPentruFactura(conturi, c8)
    If StrComp(cont, c8, vbBinaryCompare) <> 0 Then Sabloane.SeteazaClient cont
    Jurnal.Scrie pas, "CONTRACTS TEAM: Account number din Description " & conturi & _
                      IIf(Len(c8) > 0, ", in formular (C8) " & c8, ", C8 gol") & " -> factura pe contul " & cont
End Sub

' Datele din Description pentru formularul i (cel recunoscut acum in Sabloane).
Private Sub AplicaIntercompany(ByVal i As Long)
    Sabloane.SeteazaIntercompany mIcPo(i), mIcRand(i), mIcClient
End Sub

' "nume (PO ...); nume (PO ...)" pentru Log si mesaje.
Private Function ListaFormulareIc() As String
    Dim i As Long
    Dim s As String

    For i = 1 To mIcNr
        s = s & IIf(Len(s) > 0, "; ", "") & mIcNume(i) & IIf(Len(mIcPo(i)) > 0, " (PO " & mIcPo(i) & ")", "")
    Next i
    ListaFormulareIc = s
End Function

Private Function FaraZerouri(ByVal s As String) As String
    s = Trim$(s)
    Do While Len(s) > 1 And Left$(s, 1) = "0"
        s = Mid$(s, 2)
    Loop
    FaraZerouri = s
End Function

' La sfarsitul FormularDescarcat (formularul principal e verificat): celelalte formulare, fiecare verificat cu
' pasii (si PO-ul cerut, daca lipseste), apoi din nou formularul principal. Fara pasul FORMULAR_URMATOR, un
' tichet cu mai multe formulare s-ar inchide cu o singura factura: oprire inainte de SAP.
Private Sub VerificaFormulareIc(ByRef v As Variant, ByVal sarite As String, ByVal r As Long, ByVal pas As String)
    Dim i As Long, rr As Long
    Dim areUrmator As Boolean

    mIcRandStart = r
    mIcPo(1) = Sabloane.TextCampFormular("Purchase Order Number")
    If mIcNr <= 1 Then Exit Sub
    For rr = r + 1 To UBound(v, 1)
        If DeRulat(v, rr, sarite) And UCase$(Trim$(CStr(v(rr, P_ACT)))) = "FORMULAR_URMATOR" Then areUrmator = True
    Next rr
    If Not areUrmator Then
        Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & " are " & mIcNr & " formulare intercompany (" & ListaFormulareIc() & _
                  "), dar pasii " & mSistem & " nu au pasul FORMULAR_URMATOR (v3.85): s-ar face o singura factura. " & _
                  "Ia pasii livrati (foaia " & Setari.NumeFoaiePasi(mSistem) & ") sau fa facturile de mana."
    End If
    For i = 2 To mIcNr
        IncarcaFormularIc i, pas
        If Not VerificaFormular(v, sarite, r + 1) Then
            Err.Raise ERR_OPRIRE, "Flux", "Oprit: formularul " & mIcNume(i) & " are randuri pe care pasii nu le scriu."
        End If
        mIcPo(i) = Sabloane.TextCampFormular("Purchase Order Number")
    Next i
    IncarcaFormularIc 1, pas
    Jurnal.Scrie pas, "INTERCOMPANY: " & mIcNr & " formulare verificate inainte de SAP, cate o factura: " & ListaFormulareIc()
End Sub

' Formularul i devine formularul rularii (recunoscut din nou, cu datele lui din Description).
Private Sub IncarcaFormularIc(ByVal i As Long, ByVal pas As String)
    If Sabloane.Recunoaste(mIcCale(i), True) <> SablonLogica.REC_DA Or Not Sabloane.EsteIntercompany() Then
        Err.Raise ERR_CONFIG, "Flux", "Formularul " & mIcNume(i) & " nu mai e recunoscut ca Intercompany_EP1: " & Sabloane.MotivNerecunoscut()
    End If
    VerificaJackR
    AplicaIntercompany i
    mIcIdx = i
    mCale = mIcCale(i)
    Jurnal.Scrie pas, "formularul intercompany " & i & "/" & mIcNr & ": " & mIcNume(i) & _
                      IIf(Len(mIcPo(i)) > 0, " (PO " & mIcPo(i) & ")", "")
    Interfata.ActualizeazaSigur
End Sub

' FORMULAR_URMATOR (dupa FACTURA_MAIL): factura citita e a formularului curent; daca tichetul mai are un formular
' intercompany, il incarca si rularea reia de la F-22 (ReiaFormularUrmator). Altfel nu face nimic.
Private Sub FormularUrmator(ByVal pas As String)
    Dim fact As String
    Dim i As Long

    mIcSalt = False
    VerificaContinuareIc pas
    If mIcNr <= 1 Then
        If mIcNr = 1 Then mIcFactura(1) = UltimaFactura()
        Jurnal.Scrie pas, "FORMULAR_URMATOR: un singur formular in rulare"
        mRezPas = "un singur formular"
        Exit Sub
    End If
    fact = UltimaFactura()
    If Len(fact) = 0 Then Err.Raise ERR_CONFIG, "Flux", "FORMULAR_URMATOR: nu am citit factura formularului " & mIcNume(mIcIdx) & "."
    For i = 1 To mIcNr
        If i <> mIcIdx And StrComp(mIcFactura(i), fact, vbTextCompare) = 0 Then
            Err.Raise ERR_CONFIG, "Flux", "Factura " & fact & " e deja a formularului " & mIcNume(i) & ": factura formularului " & _
                      mIcNume(mIcIdx) & " nu s-a citit. Verifica in SAP."
        End If
    Next i
    mIcFactura(mIcIdx) = fact
    Jurnal.Scrie pas, "formularul " & mIcIdx & "/" & mIcNr & " (" & mIcNume(mIcIdx) & "): factura " & fact
    If mIcIdx >= mIcNr Then
        Jurnal.Scrie pas, "INTERCOMPANY: toate cele " & mIcNr & " formulare au factura: " & Replace(mFacturi, vbCrLf, ", ")
        mRezPas = "toate formularele au factura"
        Exit Sub
    End If
    IncarcaFormularIc mIcIdx + 1, pas
    mIcSalt = True
    mRezPas = "formularul " & mIcIdx & "/" & mIcNr & ": reiau de la F-22"
End Sub

' Dupa FORMULAR_URMATOR cu alt formular: rularea reia de la primul pas de dupa ASTEAPTA_FISIER (F-22), cu
' formularul nou verificat din nou; Panoul primeste pasii in plus.
Private Sub ReiaFormularUrmator(ByRef v As Variant, ByRef r As Long, ByVal sarite As String, ByRef total As Long, _
                                ByVal k As Long, ByVal pas As String)
    mIcSalt = False
    mReluate = ""                               ' v3.98: formularul nou are si el o reluare la VERIFICA
    If mIcRandStart <= 0 Or mIcRandStart >= r Then
        Err.Raise ERR_CONFIG, "Flux", "FORMULAR_URMATOR: nu stiu de unde reiau pasii (lipseste ASTEAPTA_FISIER inainte)."
    End If
    total = total + NumarPasiDeRulat(v, sarite, mIcRandStart + 1) - NumarPasiDeRulat(v, sarite, r + 1)
    r = mIcRandStart
    mSarBloc = ""
    mPopupLipsa = ""
    If Not VerificaFormular(v, sarite, r + 1) Then
        Err.Raise ERR_OPRIRE, "Flux", "Oprit: formularul " & mIcNume(mIcIdx) & " are randuri pe care pasii nu le scriu."
    End If
    Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, r + 1), total, k
    mSapActivat = False                         ' Outlook / Excel pot fi in fata: SAP se aduce din nou
    Jurnal.Scrie pas, "FORMULAR_URMATOR: formularul " & mIcIdx & "/" & mIcNr & " (" & mIcNume(mIcIdx) & ") reia de la F-22"
End Sub

' ---------------------------------------------------------------------
'  VERIFICA (v3.98): are campul in care e cursorul valoarea asteptata? Citeste campul (Ctrl+A, Ctrl+C):
'  - aceeasi valoare: merge mai departe;
'  - doar inceputul ei (litere pierdute): o scrie din nou si citeste iar;
'  - altceva: poate SAP a sarit singur in campul urmator (valoarea a umplut campul): Shift+Tab, citeste,
'    si daca acolo e valoarea, cursorul se intoarce cu Tab;
'  - altfel, cu |RELUARE:<bloc>: iese din tranzactie (/n, nimic salvat) si reia blocul o singura data, cu
'    ritmul SAP mai rar (ReiaBlocDupaVerificare); fara RELUARE sau a doua oara: oprire inainte de ENTER.
'  Clipboardul de dinainte se pune la loc.
' ---------------------------------------------------------------------
Private Sub VerificaCamp(ByVal h As LongPtr, ByVal valoare As String, ByVal pas As String)
    Dim asteptat As String, bloc As String, citit As String, citit2 As String, cheie As String
    Dim salvat As String, rez As String, srcErr As String, descr As String
    Dim cuSalvat As Boolean, lista As Boolean
    Dim nrErr As Long

    If Not RitmLogica.DesparteVerifica(valoare, asteptat, bloc) Then
        Err.Raise ERR_CONFIG, "Flux", "VERIFICA: Valoare = textul asteptat in camp (de ex. {F:Customer Number}|RELUARE:F-22)."
    End If
    asteptat = Trim$(Rezolva(asteptat))
    If Len(asteptat) = 0 Then
        Jurnal.Scrie pas, "VERIFICA: valoarea asteptata e goala in formular: nu am ce verifica"
        mRezPas = "nimic de verificat"
        Exit Sub
    End If

    ' textul din clipboard (de ex. copiat de tine) se pune la loc la sfarsit
    On Error Resume Next
    salvat = Clipboard.Citeste()
    cuSalvat = (Err.Number = 0 And Len(salvat) > 0)
    Err.Clear
    On Error GoTo Esec

    lista = SapNavigare.EsteListaIstoric(GetForegroundWindow())
    If Not SapNavigare.InchideListaIstoric(h) Then
        Err.Raise ERR_FEREASTRA, "Flux", "VERIFICA: fereastra SAP a pasului nu e in fata, nu pot citi campul. " & MesajNimicSalvat()
    End If
    If lista Then Jurnal.Scrie pas, "VERIFICA: lista de istoric era deschisa peste camp: am inchis-o (cursorul ramane in camp)"

    citit = CitesteCampSap(h)
    rez = RitmLogica.ComparaCamp(asteptat, citit)
    If rez = RitmLogica.CAMP_PARTIAL Then
        Jurnal.Scrie pas, "VERIFICA: in camp e doar " & RitmLogica.TextCititLog(citit) & " din '" & asteptat & "': scriu din nou"
        Tastatura.ApasaTaste "CTRL+A", h
        If Not Tastatura.TasteazaText(asteptat, h) Then
            Clipboard.Pune asteptat
            Tastatura.ApasaTaste "CTRL+V", h
        End If
        citit = CitesteCampSap(h)
        rez = RitmLogica.ComparaCamp(asteptat, citit)
    End If
    If rez = RitmLogica.CAMP_OK Then
        Jurnal.Scrie pas, "VERIFICA: campul are '" & asteptat & "'"
        mRezPas = "campul are valoarea"
        GoTo Iesire
    End If

    ' SAP a sarit singur in campul urmator (valoarea a umplut campul)?
    Tastatura.ApasaTaste "SHIFT+TAB", h
    citit2 = CitesteCampSap(h)
    If RitmLogica.ComparaCamp(asteptat, citit2) = RitmLogica.CAMP_OK Then
        Tastatura.ApasaTaste "TAB", h
        Jurnal.Scrie pas, "VERIFICA: '" & asteptat & "' e in camp; SAP sarise singur in campul urmator (" & _
                          RitmLogica.TextCititLog(citit) & "), cursorul a ramas acolo"
        mRezPas = "campul are valoarea"
        GoTo Iesire
    End If

    mReluareMotiv = "VERIFICA (" & pas & "): in campul unde trebuia '" & asteptat & "' am gasit " & _
                    RitmLogica.TextCititLog(citit) & " (in cel de dinainte " & RitmLogica.TextCititLog(citit2) & _
                    "): tastele au luat-o inaintea SAP."
    Jurnal.Scrie pas, mReluareMotiv
    cheie = ";" & mRandPas & ";"
    If Len(bloc) > 0 And InStr(mReluate, cheie) = 0 Then
        mReluate = mReluate & cheie
        mReluareBloc = bloc
        mReluareH = h
        mRezPas = "camp gresit: reiau blocul " & bloc
        GoTo Iesire
    End If
    Err.Raise ERR_CONFIG, "Flux", mReluareMotiv & IIf(Len(bloc) > 0, " Am reluat deja blocul " & bloc & " o data.", "") & _
              " " & MesajNimicSalvat()

Iesire:
    If cuSalvat Then PuneClipboardSigur salvat
    Exit Sub
Esec:
    nrErr = Err.Number
    srcErr = Err.Source
    descr = Err.Description
    If cuSalvat Then PuneClipboardSigur salvat      ' (sterge Err: l-am retinut inainte)
    Err.Raise nrErr, srcErr, descr
End Sub

Private Function MesajNimicSalvat() As String
    MesajNimicSalvat = "Robotul s-a oprit la VERIFICA, inainte de pasii urmatori (de ex. ENTER). Verifica ecranul SAP."
End Function

' Textul campului in care e cursorul (Ctrl+A, Ctrl+C); "" = gol sau nu se poate copia. Dupa citire, End: fara
' selectie, ca tastele urmatoare sa nu inlocuiasca textul.
Private Function CitesteCampSap(ByVal h As LongPtr) As String
    If Not GolesteClipboardSigur() Then
        Err.Raise ERR_CLIPBOARD, "Flux", "VERIFICA: clipboardul e ocupat de alt program, nu pot citi campul. " & MesajNimicSalvat()
    End If
    Tastatura.ApasaTaste "CTRL+A CTRL+C", h
    CitesteCampSap = TextClipboardSigur(1.5)
    Tastatura.ApasaTaste "END", h
End Function

Private Sub PuneClipboardSigur(ByVal text As String)
    On Error Resume Next
    Clipboard.Pune text
End Sub

' ---------------------------------------------------------------------
'  v4.12: ASTEAPTA_SCHIMBARE cu |MIN:<px>: dupa tastele care deschid un tab (de ex. Conditions dupa SCB Ind.),
'  ecranul trebuie sa se fi schimbat mult (un tab nou: zeci de mii de pixeli). Mai putin = tastele n-au ajuns unde
'  trebuia (AFC0008280, AFC0008292: SCB Ind. gri, iar ZR03 / textul au ajuns in Bewilligungsort).
'  Cu |FARA_SCB:<bloc>: SCB Ind. e gri la aceasta comanda -> iesire fara salvare (/n) si comanda de la inceputul
'  blocului, fara SCB (o singura data). Fara FARA_SCB, sau a doua oara: oprire inainte de salvare.
' ---------------------------------------------------------------------
Private Sub VerificaSchimbareMinima(ByVal h As LongPtr, ByVal stare As String, ByVal minPx As Long, _
                                    ByVal blocFaraScb As String, ByVal pas As String)
    Dim px As Long
    Dim motiv As String

    px = SapNavigare.UltimaSchimbarePx()
    If px < 0 Then
        Jurnal.Scrie pas, "MIN " & minPx & " px: schimbarea nu s-a putut masura (alta fereastra sau fara copia ecranului); merg mai departe"
        Exit Sub
    End If
    If Not RitmLogica.SchimbareSubMinim(px, minPx, stare) Then
        Jurnal.Scrie pas, "MIN " & minPx & " px: ecranul s-a schimbat " & px & " px (" & stare & "), tabul s-a deschis"
        Exit Sub
    End If

    motiv = "ecranul s-a schimbat doar " & px & " px dupa taste (un tab deschis inseamna cel putin " & minPx & _
            " px): tabul nu s-a deschis, tastele au ajuns in alt loc"
    If Len(blocFaraScb) > 0 And Not Sabloane.ScbGriPt() Then
        Sabloane.MarcheazaScbGriPt
        mReluareMotiv = "SCB (" & pas & "): dupa SCB Ind. " & motiv & ". SCB Ind. e gri in SAP la aceasta comanda."
        mReluareBloc = blocFaraScb
        mReluareFaraScb = True
        mReluareH = h
        Jurnal.Scrie pas, mReluareMotiv & " Ies din comanda fara salvare (/n) si o reiau fara SCB."
        mRezPas = "SCB Ind. gri: reiau comanda fara SCB"
        Exit Sub
    End If
    Err.Raise ERR_CONFIG, "Flux", "(" & pas & ") " & motiv & ". Robotul s-a oprit inainte de salvare: verifica ecranul SAP " & _
              "(comanda nu e salvata; /n o paraseste)."
End Sub

' v4.12: primul rand cu blocul dat din toti pasii rularii (reluarea fara SCB porneste comanda de la capat,
' si la formularele PT cu mai multe pozitii); 0 = nu e.
Private Function PrimulRandBlocRulare(ByRef v As Variant, ByVal bloc As String) As Long
    Dim i As Long

    For i = LBound(v, 1) To UBound(v, 1)
        If StrComp(Trim$(CStr(v(i, P_BLOC))), Trim$(bloc), vbTextCompare) = 0 Then
            PrimulRandBlocRulare = i
            Exit Function
        End If
    Next i
End Function

' v4.12: pasii de la prim la r se pot relua dupa /n (doar navigare in SAP, fara documente create)? "" = da.
Private Function ProblemaReluareDeLa(ByRef v As Variant, ByVal prim As Long, ByVal r As Long) As String
    Dim i As Long

    For i = prim To r
        If Len(Trim$(CStr(v(i, P_NR)))) > 0 And EditorPasi.EsteActiv(v, i) Then
            If Not RitmLogica.PasReluabil(CStr(v(i, P_ACT)), CStr(v(i, P_FER)), CStr(v(i, P_CREEAZA))) Then
                ProblemaReluareDeLa = "pasul " & Trim$(CStr(v(i, P_NR))) & " (" & UCase$(Trim$(CStr(v(i, P_ACT)))) & _
                                      ") face mai mult decat taste in SAP."
                Exit Function
            End If
        End If
    Next i
End Function

' v3.98: dupa VERIFICA cu valoarea in alt camp: iesire din tranzactie fara salvare (/n) si rularea reia de la
' primul pas al blocului, cu ritmul SAP prudent (liniste mai lunga dupa fiecare tasta) pana la sfarsitul tichetului.
' v4.12: dupa SCB Ind. gri (VerificaSchimbareMinima), comanda de la primul pas al blocului din toata rularea, fara SCB
' si fara ritm prudent (tastele nu au luat-o inaintea SAP).
Private Sub ReiaBlocDupaVerificare(ByRef v As Variant, ByRef r As Long, ByVal sarite As String, ByRef total As Long, _
                                   ByVal k As Long, ByVal pas As String)
    Dim bloc As String, problema As String
    Dim prim As Long
    Dim faraScb As Boolean

    bloc = mReluareBloc
    mReluareBloc = ""
    faraScb = mReluareFaraScb
    mReluareFaraScb = False
    If faraScb Then
        prim = PrimulRandBlocRulare(v, bloc)
        If prim > 0 Then problema = ProblemaReluareDeLa(v, prim, r)
    Else
        prim = EditorPasi.PrimulRandBloc(v, r, bloc)
        problema = EditorPasi.ProblemaReluare(v, r, bloc)
    End If
    If Len(problema) = 0 And mDeLa > 0 Then
        If CLng(Val(CStr(v(prim, P_NR)))) < mDeLa Then
            problema = "rularea a pornit cu Continua de la pasul " & mDeLa & ", deci pasii de la inceputul blocului " & bloc & " nu sunt in rulare."
        End If
    End If
    If prim = 0 Or Len(problema) > 0 Then
        Err.Raise ERR_CONFIG, "Flux", mReluareMotiv & " Nu reiau blocul: " & problema & " " & MesajNimicSalvat()
    End If
    IesiDinTranzactie mReluareH, pas
    If Not faraScb Then SapRitm.SetPrudent True
    total = total + NumarPasiDeRulat(v, sarite, prim) - NumarPasiDeRulat(v, sarite, r + 1)
    r = prim - 1
    mSarBloc = ""
    mPopupLipsa = ""
    mDupaLiniste = False
    Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, r + 1), total, k
    If faraScb Then
        Jurnal.Scrie pas, "SCB Ind. gri: am iesit din comanda fara salvare (/n); reiau blocul " & bloc & " de la pasul " & _
                          CStr(v(prim, P_NR)) & ", fara SCB"
    Else
        Jurnal.Scrie pas, "VERIFICA: am iesit din tranzactie fara salvare (/n); reiau blocul " & bloc & " de la pasul " & _
                          CStr(v(prim, P_NR)) & ", cu ritm SAP mai rar (" & SapRitm.DescriereStart() & ")"
    End If
End Sub

' v3.98: iesire din tranzactia curenta fara salvare (/n in caseta de comanda), pana la SAP Easy Access.
Private Sub IesiDinTranzactie(ByVal h As LongPtr, ByVal pas As String)
    If h = 0 Then h = SapNavigare.AsteaptaFereastra(ClaseFereastra("SAP"), "", 5, True, False, False)
    SapNavigare.InchideListaIstoric h
    Tastatura.ApasaTaste "CTRL+/", h
    PauzaFixa 300
    Clipboard.Pune "/n"
    Tastatura.ApasaTaste "CTRL+V", h
    PauzaFixa 150
    Tastatura.ApasaTaste "ENTER", h
    If SapNavigare.AsteaptaFereastra(ClaseFereastra("SAP"), "SAP Easy Access", 15, False, False, False, True) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", mReluareMotiv & " Am dat /n, dar SAP nu a ajuns la SAP Easy Access in 15 s. " & MesajNimicSalvat()
    End If
End Sub

' "Continua de la pasul" (v3.85): robotul nu stie ce formulare intercompany ale tichetului au deja factura. Daca
' tichetul are mai multe formulare, rularea se opreste inainte de binder si de inchidere (restul se face de mana).
Private Sub VerificaContinuareIc(ByVal pas As String)
    Dim sysId As String, descr As String, lista As String
    Dim ids() As String, nume() As String, campuri() As String
    Dim n As Long, i As Long
    Dim s As String

    If mDeLa = 0 Or mIcNr > 0 Or mIcContinuareOk Then Exit Sub
    If Not Sabloane.EsteIntercompany() Or Len(mTichet) = 0 Then Exit Sub
    If mDryRun Then
        Jurnal.Scrie pas, "Test: la Continua de la pasul, un tichet intercompany cu mai multe formulare se opreste aici (in Real)"
        Exit Sub
    End If
    Interfata.Stare "Tichete: caut formularele tichetului " & mTichet & "..."
    Browser.Porneste
    sysId = mTichetSysId
    If Len(sysId) = 0 Then sysId = Tichete.SysIdDupaNumar(mTichet)
    Tichete.DescriereSiAtasamente sysId, descr, lista
    n = BrowserLogica.AtasamenteFormulare(lista, ids, nume, campuri)
    If n > 1 Then
        For i = 1 To n
            s = s & IIf(Len(s) > 0, "; ", "") & nume(i)
        Next i
        Err.Raise ERR_CONFIG, "Flux", "Continua de la pasul: tichetul " & mTichet & " are " & n & " formulare (" & s & "). Robotul nu " & _
                  "stie care au deja factura: termina de mana facturile ramase, binder-ul si inchiderea tichetului. Facturile " & _
                  "din Rezultate pentru acest fisier: " & IIf(Len(mFacturi) > 0, Replace(mFacturi, vbCrLf, ", "), "niciuna") & "."
    End If
    mTichetSysId = sysId
    mIcContinuareOk = True
End Sub

' Ultima factura citita (a formularului curent; {FACTURA}). "" daca niciuna.
Private Function UltimaFactura() As String
    Dim p() As String
    Dim i As Long

    p = Split(BrowserLogica.FacturiPeRanduri(mFacturi), vbLf)
    For i = UBound(p) To LBound(p) Step -1
        If Len(Trim$(p(i))) > 0 Then
            UltimaFactura = Trim$(p(i))
            Exit Function
        End If
    Next i
End Function

' Conditiile pasilor EP1 (v3.85): {INTERCOMPANY} / {FARA_INTERCOMPANY} ("DA" sau gol, dupa formular),
' {BUSINESS_AREA} (Config BusinessAreaIntercompany, implicit 1090; doar la intercompany cu Cost Centre in formular)
' si {FARA_BUSINESS_AREA} ("DA" la intercompany fara Cost Centre).
Private Function TokeniIntercompany(ByVal s As String) As String
    Dim ic As Boolean, cererePdf As Boolean, cuCentru As Boolean
    Dim ba As String

    If InStr(s, "INTERCOMPANY}") = 0 And InStr(s, "BUSINESS_AREA}") = 0 And InStr(s, "{ITEM2_STANDARD}") = 0 Then
        TokeniIntercompany = s
        Exit Function
    End If
    ic = Sabloane.EsteIntercompany()
    cererePdf = Sabloane.EsteCererePdf()
    If ic Or cererePdf Then cuCentru = (Len(Trim$(Sabloane.TextCampFormular("Cost Centre"))) > 0)
    If ic And cuCentru Then
        ba = Trim$(Setari.CfgPentruProfil("BusinessAreaIntercompany", Binder.SISTEM_SPARES, "1090"))
        If Len(ba) = 0 Then ba = "1090"
    ElseIf cererePdf And cuCentru Then
        ba = "1090"
    End If
    s = Replace(s, "{FARA_INTERCOMPANY}", IIf(ic, "", "DA"))
    s = Replace(s, "{INTERCOMPANY}", IIf(ic, "DA", ""))
    s = Replace(s, "{FARA_BUSINESS_AREA}", IIf(ic And Not cuCentru, "DA", ""))
    s = Replace(s, "{BUSINESS_AREA}", ba)
    s = Replace(s, "{ITEM2_STANDARD}", IIf(ic Or (cererePdf And cuCentru), "", "DA"))
    TokeniIntercompany = s
End Function

' Intercompany_EP1: clientul (Account din F-22) lipseste din Description si din formular (C8): il cere inainte de
' SAP (o data pe tichet); in lista de tichete, tichetul se sare.
Private Sub CereClientIc()
    Dim nr As String

    If Len(mIcClient) = 0 Then
        If mModLista Then
            Err.Raise ERR_CONFIG, "Flux", "Intercompany_EP1: nu gasesc numarul clientului in Description-ul tichetului " & _
                      "(""Customer number: ..."") si nici in formular (C8)."
        End If
        AduExcelInFata
        nr = Trim$(InputBox("Nu gasesc numarul clientului in Description-ul tichetului (""Customer number: ..."") si nici " & _
                            "in formular (C8)." & vbCrLf & vbCrLf & "Scrie numarul clientului pentru F-22 (Account):", _
                            "Robot SAP - client intercompany", ""))
        If Len(nr) = 0 Or Not (nr Like String$(Len(nr), "#")) Then
            Err.Raise ERR_CONFIG, "Flux", "Nu ai introdus numarul clientului (doar cifre): rularea se opreste inainte de SAP."
        End If
        mIcClient = nr
        Jurnal.Scrie "Formular", "Intercompany_EP1: client introdus de utilizator: " & nr
    End If
    Sabloane.SeteazaClientIntercompany mIcClient
End Sub

' Tichetul (sau formularul descarcat fara tichet) apare deja procesat in Rezultate: in lista se sare, altfel intreb.
' v3.79: se verifica imediat dupa recunoastere, inainte de aprobarea ServiceNow (care poate scrie in tichet) si de binder.
Private Sub VerificaDejaProcesat(ByVal dryRun As Boolean)
    If dryRun Then Exit Sub
    If Len(mTichet) > 0 Then
        If TichetProcesat(mTichet) Then
            If mModLista Then
                Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & " apare deja in foaia Rezultate ca procesat."
            End If
            AduExcelInFata
            If MsgBox("Tichetul " & mTichet & " apare deja in foaia Rezultate ca procesat." & vbCrLf & vbCrLf & _
                      "Daca il rulezi din nou, se pot crea comenzi si facturi DUBLE." & vbCrLf & "Continui?", _
                      vbYesNo + vbDefaultButton2 + vbExclamation + vbSystemModal, "Robot SAP") <> vbYes Then
                Err.Raise ERR_OPRIRE, "Flux", "Oprit de utilizator: tichetul " & mTichet & " era deja procesat."
            End If
        End If
    ElseIf AFostProcesat(mCale) Then
        If mModLista Then
            Err.Raise ERR_CONFIG, "Flux", "Formularul descarcat apare deja in foaia Rezultate ca procesat."
        End If
        AduExcelInFata
        If MsgBox("Formularul descarcat apare deja in foaia Rezultate ca procesat:" & vbCrLf & mCale & vbCrLf & vbCrLf & _
                  "Daca il rulezi din nou, se pot crea comenzi DUBLE." & vbCrLf & "Continui?", _
                  vbYesNo + vbDefaultButton2 + vbExclamation + vbSystemModal, "Robot SAP") <> vbYes Then
            Err.Raise ERR_OPRIRE, "Flux", "Oprit de utilizator: formularul descarcat era deja procesat."
        End If
    End If
End Sub

Private Function PregatestePozitiiPt(ByRef v As Variant) As Boolean
    Dim plan As Variant, nrPozitii As Long

    If StrComp(mSistem, "PT", vbTextCompare) <> 0 Then Exit Function
    nrPozitii = Sabloane.NrPozitiiPt()
    If nrPozitii <= 1 Then Exit Function
    plan = PtPasi.PlanPozitii(v, nrPozitii)
    If Not IsArray(plan) Then
        Err.Raise ERR_CONFIG, "Flux", "Formularul PT are " & nrPozitii & " materiale, dar lipsesc pasii de introducere sau detaliere din Pasi_PT."
    End If
    v = plan
    Jurnal.Scrie "Flux", "PT: plan extins pentru " & nrPozitii & " pozitii din formular."
    PregatestePozitiiPt = True
End Function

' Rularea trece pe pasii altui sistem (cel al formularului descarcat): continui de dupa pasul
' lui ASTEAPTA_FISIER (fara el, de la primul pas). k = pasii rulati pana acum.
Private Sub SchimbaSistem(ByVal sistem As String, ByRef v As Variant, ByRef r As Long, ByRef sarite As String, _
                          ByRef total As Long, ByVal k As Long, ByVal pas As String)
    Dim ws As Worksheet
    Dim i As Long, rNou As Long

    Setari.CfgSet "SistemActiv", sistem
    Setari.InvalideazaCache
    Setari.VerificaProfil
    mSistem = Setari.ProfilActiv()
    Set ws = Setari.FoaiePasiActiva()
    v = EditorPasi.CitestePasi(ws)
    ValideazaPasi ws, v
    ' starea pasilor continua pe foaia noului sistem
    Set mFoaiePasi = ws
    mRandPas = 0
    EditorPasi.StareRulareInceput mFoaiePasi
    sarite = EditorPasi.BlocuriSariteEfective(mSistem)
    For i = 1 To UBound(v, 1)
        If DeRulat(v, i, sarite) Then
            If UCase$(Trim$(CStr(v(i, P_ACT)))) = "ASTEAPTA_FISIER" Then
                rNou = i
                Exit For
            End If
        End If
    Next i
    r = rNou
    total = k + NumarPasiDeRulat(v, sarite, r + 1)
    Interfata.InceputRulare ListaBlocuriDeRulat(v, sarite, r + 1), total, k
    Jurnal.Scrie pas, "sistemul " & mSistem & " (dupa formular): continui cu pasii lui" & _
                      IIf(rNou > 0, ", de dupa pasul " & CStr(v(rNou, P_NR)), ", de la primul pas")
    If mCuPoze Then mRaport = mRaport & vbTab & vbTab & "--- sistemul " & mSistem & " (ales dupa formularul din tichet)" & vbCrLf
End Sub

' ---------------------------------------------------------------------
'  "Continua de la pasul" (v3.36)
' ---------------------------------------------------------------------
' Fisierul rularii intrerupte: in Process files mode cel ales de mana in Panou; altfel (si mereu
' in Process tickets mode, unde alegerea de mana ramasa in Config nu conteaza) cel al ultimei
' rulari din Rezultate (nu "ultimul din Downloads": acolo pot fi exporturile rularii).
Private Function CaleContinuare() As String
    Dim cale As String

    If Not EditorPasi.ModTichete() And Not Fisier.SursaAutomata() Then cale = Fisier.CaleIntrare()
    If Len(cale) = 0 Then cale = RezultateLogica.UltimulFisier(RanduriRezultate())
    If Len(cale) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Continua de la pasul: foaia Rezultate e goala, deci nu stiu ce fisier continui. " & _
                  "Alege fisierul de mana (Panou > Alege fisierul...)."
    End If
    If Len(Dir$(cale)) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Continua de la pasul: fisierul ultimei rulari nu mai exista:" & vbCrLf & cale & vbCrLf & _
                  "Alege-l de mana (Panou > Alege fisierul...)."
    End If
    CaleContinuare = cale
End Function

' Array(tichet, comenzi, facturi) pentru fisier, din foaia Rezultate.
Private Function StareDinRezultate(ByVal cale As String) As Variant
    StareDinRezultate = RezultateLogica.StareContinuare(RanduriRezultate(), cale)
End Function

' Randurile foii Rezultate (1..n, 1..R_NR_COL); Empty daca nu e niciunul.
Private Function RanduriRezultate() As Variant
    Dim ws As Worksheet
    Dim ultim As Long

    RanduriRezultate = Empty
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_REZ)
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim <= Foi.RAND_CAP_REZ Then Exit Function
    RanduriRezultate = ws.Range(ws.Cells(Foi.RAND_CAP_REZ + 1, 1), ws.Cells(ultim, Foi.R_NR_COL)).Value
End Function

' Blocurile de tichete ale sistemului scoase din lista blocurilor sarite (inchiderea tichetului ruleaza).
Private Function FaraBlocuriTichet(ByVal sistem As String, ByVal sarite As String) As String
    Dim parti() As String
    Dim i As Long

    parti = Split(EditorPasi.BlocuriTichetSistem(sistem), ";")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If EditorPasi.InLista(parti(i), sarite) Then sarite = EditorPasi.ComutaInLista(parti(i), sarite)
        End If
    Next i
    FaraBlocuriTichet = sarite
End Function

' Pasii de dinainte de mDeLa devin inactivi (doar in rularea asta, nu in foaie). De la mDeLa
' trebuie sa fie macar un pas de rulat, si niciunul care ia un tichet nou sau asteapta un fisier nou.
Private Sub PregatesteContinuarea(ByRef v As Variant, ByVal sarite As String)
    Dim r As Long, ultim As Long, nRamase As Long
    Dim act As String

    For r = 1 To UBound(v, 1)
        If DeRulat(v, r, sarite) Then
            If CLng(v(r, P_NR)) > ultim Then ultim = CLng(v(r, P_NR))
            If CLng(v(r, P_NR)) < mDeLa Then
                v(r, P_ACTIV) = "NU"
            Else
                nRamase = nRamase + 1
                act = UCase$(Trim$(CStr(v(r, P_ACT))))
                If act = "TICHET_DESCHIDE" Or act = "ASTEAPTA_FISIER" Then
                    Err.Raise ERR_CONFIG, "Flux", "Continua de la pasul " & mDeLa & ": pasul " & CStr(v(r, P_NR)) & " (" & act & _
                              ") ar lua un tichet / fisier nou. Pentru o rulare de la inceput apasa PORNESTE."
                End If
            End If
        End If
    Next r
    If nRamase = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Continua de la pasul " & mDeLa & ": nu am niciun pas activ de la " & mDeLa & _
                  " incolo (ultimul pas al sistemului " & mSistem & " este " & ultim & ")."
    End If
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

' In Rezultate exista dovada ca documentul SAP al tichetului a fost finalizat?
Private Function TichetProcesat(ByVal tichet As String) As Boolean
    Dim randuri As Variant

    randuri = RanduriRezultate()
    TichetProcesat = RezultateLogica.TichetProcesat(randuri, tichet)
End Function

' Pasii activi ai sistemului scriu valori din formular ({F:...})?
Private Function PasiCuFormular(ByVal profil As String) As Boolean
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long

    On Error GoTo Gata
    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Exit Function
    v = EditorPasi.CitestePasi(ws)
    For r = 1 To UBound(v, 1)
        If EditorPasi.EsteActiv(v, r) And InStr(CStr(v(r, P_VAL)), "{F:") > 0 Then
            PasiCuFormular = True
            Exit Function
        End If
    Next r
Gata:
End Function

' Primul sistem cu pasi de tichete (blocul Tichet, acelasi la toate); "" daca niciunul.
Private Function SistemCuTichete() As String
    Dim p As Variant

    For Each p In Setari.Profile()
        If Len(EditorPasi.BlocuriTichetSistem(CStr(p))) > 0 Then
            SistemCuTichete = CStr(p)
            Exit Function
        End If
    Next p
End Function

' Singurul sistem ai carui pasi nu scriu din formular (de ex. S4 langa PT); "" daca nu e exact unul.
Private Function SistemFaraFormular() As String
    Dim p As Variant
    Dim n As Long, gasit As String

    For Each p In Setari.Profile()
        If Not PasiCuFormular(CStr(p)) Then
            n = n + 1
            gasit = CStr(p)
        End If
    Next p
    If n = 1 Then SistemFaraFormular = gasit
End Function

' Lista de istoric a SAP (TypeAheadPopup) a fost in fata in acest pas: o notez in Log.
Private Sub ScrieListaIstoric(ByVal pas As String)
    Dim n As Long

    n = SapNavigare.ListaIstoricVazuta()
    If n = 0 Then Exit Sub
    mListaIstoric = mListaIstoric + 1
    Jurnal.Scrie pas, "lista de istoric a SAP (TypeAheadPopup) era deschisa peste ecran; am trecut de ea"
End Sub

' v3.98: asteptarile dupa taste din acest pas (doar daca una a fost lunga) si trecerea pe ritmul simplu.
Private Sub ScrieRitm(ByVal pas As String)
    Dim s As String

    s = SapRitm.RezumatPas()
    If Len(s) > 0 Then Jurnal.Scrie pas, s
    s = SapRitm.MotivSimpluNou()
    If Len(s) > 0 Then Jurnal.Scrie pas, s
End Sub

' Operatiile care au tinut Excel ocupat in acest pas (vezi Jurnal.NotaLenta).
Private Sub ScrieLente(ByVal pas As String)
    Dim s As String

    s = Jurnal.PreiaLente()
    If Len(s) > 0 Then Jurnal.Scrie pas, "LENT: " & s
End Sub

' TEXT scurt, pe un singur rand: se tasteaza direct (TextPrinTaste = DA).
' Tranzactiile din caseta de comanda (dupa CTRL+/) merg mereu cu Ctrl+V:
' acolo SAP GUI deschide lista de cautare a tranzactiilor la fiecare litera
' tastata (v3.3 se oprea acolo). La fel textele lungi sau cu Enter/Tab.
Private Function TextDeTastat(ByVal text As String) As Boolean
    If Not Setari.CfgBoolOptional("TextPrinTaste", True) Then Exit Function
    If Right$(mUltimeleTaste, 6) = "CTRL+/" Then Exit Function
    If Len(text) = 0 Or Len(text) > 200 Then Exit Function
    If InStr(text, vbCr) > 0 Or InStr(text, vbLf) > 0 Or InStr(text, vbTab) > 0 Then Exit Function
    TextDeTastat = True
End Function

' Pasii cu {F:...}: campurile exista si au valori in formular (inainte de SAP).
' Randuri de tabel completate pe care pasii nu le scriu: intreaba. False = renunta.
Private Function VerificaFormular(ByRef v As Variant, ByVal sarite As String, Optional ByVal deLa As Long = 1) As Boolean
    Dim r As Long
    Dim text As String, probleme As String, problema As String, avertizare As String
    Dim bloc As String, sarBloc As String
    Dim folosesteFormular As Boolean
    Dim combinatie As String, centru As String
    Dim lipsa As String, vertrag As String
    Dim pasFaraPo As String, problemaPo As String
    Dim faraPoRuleaza As Boolean

    VerificaFormular = True
    For r = deLa To UBound(v, 1)
        If SablonLogica.PasFolosesteFormular(CStr(v(r, P_VAL))) And EditorPasi.EsteActiv(v, r) Then folosesteFormular = True
        If DeRulat(v, r, sarite) Then
            If InStr(CStr(v(r, P_VAL)), "{F:") > 0 Then text = text & vbLf & CStr(v(r, P_VAL))
        End If
    Next r
    If Len(text) = 0 Then
        ' formular recunoscut, dar pasii nu scriu nimic din el: sunt pasii altui flux (de ex. copiati de la S4)
        If Sabloane.StareCurenta() = SablonLogica.REC_DA And Not folosesteFormular Then
            Err.Raise ERR_CONFIG, "Flux", "Fisierul este formularul " & Sabloane.SablonCurent() & ", dar pasii sistemului " & Setari.ProfilActiv() & _
                      " nu scriu nicio valoare din el ({F:...}) si nici nu il incarca ({CALE_FISIER}): probabil sunt pasii copiati de la alt sistem." & vbCrLf & vbCrLf & _
                      "Inregistreaza fluxul facut de mana cu ""Invata sistem nou"" (cu acest fisier ales), apoi Interpreteaza si Aplica."
        End If
        Exit Function
    End If
    If Sabloane.StareCurenta() <> SablonLogica.REC_DA Then Err.Raise ERR_CONFIG, "Flux", Sabloane.MesajFaraFormular()

    ' EP1 JackR_EP1 (v3.73): doar foaia Credit, ambele foi, moneda necunoscuta, Net + VAT <> Gross -> oprire inainte de SAP
    VerificaJackR
    ' EP1 Chargeable (v3.57) / JackR_EP1 (v3.73): daca PO-ul nu s-a putut extrage (Text Description, respectiv
    ' Contact Name/Reference No), intreaba utilizatorul inainte de SAP. ContractsTeam_EP1 (v3.96) nu are PO: Text din
    ' F-22 = Any other details (C41).
    If Sabloane.EsteFacturaSimpla() And Not Sabloane.EsteCererePdf() And Not Sabloane.EsteContractsTeam() And _
       Len(Trim$(Sabloane.TextCampFormular("Purchase Order Number"))) = 0 Then
        For r = deLa To UBound(v, 1)
            If DeRulat(v, r, sarite) And CLng(Val(CStr(v(r, P_NR)))) >= mDeLa Then
                If InStr(CStr(v(r, P_VAL)), "{F:Purchase Order Number") > 0 Then
                    CerePoChargeable
                    Exit For
                End If
            End If
        Next r
    End If

    ' v3.85: intercompany: clientul vine din Description; daca lipseste si din formular (C8), il cere inainte de SAP
    If Sabloane.EsteIntercompany() Then
        If Len(Trim$(Sabloane.TextCampFormular("Customer Number"))) = 0 Then CereClientIc
    End If

    ' PT (v3.73): combinatia cere centru de cost, dar J35 e gol sau e Profit Center: tichetul se sare inainte de SAP
    ' (in lista de tichete apare in raportul de la final)
    For r = deLa To UBound(v, 1)
        If DeRulat(v, r, sarite) And CLng(Val(CStr(v(r, P_NR)))) >= mDeLa Then
            If InStr(1, CStr(v(r, P_VAL)), "|CENTRU_ANTET_PT}", vbTextCompare) > 0 Then
                If Sabloane.LipsaCentruCostPt(combinatie, centru) Then
                    Err.Raise ERR_CONFIG, "Flux", "Nu are cost center (J35: " & IIf(Len(centru) > 0, centru, "gol") & _
                              "), desi combinatia " & IIf(Len(combinatie) > 0, combinatie, "(goala)") & " il cere. Tichetul nu a intrat in SAP."
                End If
                Exit For
            End If
        End If
    Next r

    ' PT (v3.74): la ZLA8 / SAN tot Vertragsnummer (H75) intra in textul facturii; PO-ul si tichetul CS trebuie
    ' sa fie pe document, deci fara ele tichetul se sare inainte de SAP (in lista apare in raportul de la final)
    For r = deLa To UBound(v, 1)
        If DeRulat(v, r, sarite) And CLng(Val(CStr(v(r, P_NR)))) >= mDeLa Then
            If InStr(1, CStr(v(r, P_VAL)), "|RAND_NOU_PO_PT}", vbTextCompare) > 0 Then
                lipsa = Sabloane.LipsaReferinteVanzarePt(vertrag)
                If Len(lipsa) > 0 Then
                    Err.Raise ERR_CONFIG, "Flux", "La ZLA8 / SAN lipseste " & lipsa & " din Vertragsnummer (H75: " & _
                              IIf(Len(Trim$(vertrag)) > 0, "'" & Left$(Replace(Replace(vertrag, vbCr, ""), vbLf, " "), 150) & "'", "gol") & _
                              "). Trebuie sa fie pe document. Tichetul nu a intrat in SAP."
                End If
                Exit For
            End If
        End If
    Next r

    For r = deLa To UBound(v, 1)
        If DeRulat(v, r, sarite) Then
            ' blocul de dupa un DACA gol nu ruleaza: valorile lui nu se cer
            bloc = Trim$(CStr(v(r, P_BLOC)))
            If Len(sarBloc) > 0 And StrComp(bloc, sarBloc, vbTextCompare) <> 0 Then sarBloc = ""
            If Len(sarBloc) = 0 Then
                If UCase$(Trim$(CStr(v(r, P_ACT)))) = "DACA" Then
                    If ConditieGoala(CStr(v(r, P_VAL)), problema) Then sarBloc = bloc
                    If Len(problema) > 0 Then probleme = probleme & vbCrLf & "  - pasul " & CStr(v(r, P_NR)) & " (DACA): " & problema
                ElseIf InStr(CStr(v(r, P_VAL)), "{F:") > 0 Then
                    problema = Sabloane.ProblemaValoare(CStr(v(r, P_VAL)))
                    ' PT (v3.95): Purch. Order No. fara PO (nu e ZLA8 / SAN) nu opreste: avertisment dupa verificare
                    If Len(problema) > 0 And Len(pasFaraPo) = 0 Then
                        If Sabloane.PoLipsaPt(CStr(v(r, P_VAL))) Then
                            pasFaraPo = CStr(v(r, P_NR))
                            faraPoRuleaza = (CLng(Val(CStr(v(r, P_NR)))) >= mDeLa)
                            problemaPo = problema
                            problema = ""
                        End If
                    End If
                    If Len(problema) > 0 Then probleme = probleme & vbCrLf & "  - pasul " & CStr(v(r, P_NR)) & ": " & problema
                End If
            End If
        End If
    Next r
    If Len(probleme) > 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasii scriu in SAP valori din formular care lipsesc:" & probleme & vbCrLf & vbCrLf & _
                  "Completeaza formularul sau corecteaza pasii (foaia " & Setari.NumeFoaiePasi(Setari.ProfilActiv()) & ")."
    End If
    If Len(pasFaraPo) > 0 Then AvertizarePoLipsaPt pasFaraPo, problemaPo, faraPoRuleaza

    ' EP1 (v3.48): codul de TVA se stabileste acum (necunoscut = oprire, 0% = intrebare), nu in SAP
    For r = deLa To UBound(v, 1)
        ' la Continua de la pasul N, doar pasii de la N (cei de dinainte nu se mai fac)
        If DeRulat(v, r, sarite) And CLng(Val(CStr(v(r, P_NR)))) >= mDeLa Then
            If InStr(CStr(v(r, P_VAL)), "{COD_TVA}") > 0 Then
                Call CodTvaRulare
                Exit For
            End If
        End If
    Next r

    avertizare = Sabloane.AvertizareRanduri(text)
    If Len(avertizare) > 0 Then
        If mModLista Then
            Err.Raise ERR_CONFIG, "Flux", "Formularul are completate si randuri pe care pasii nu le scriu in SAP."
        End If
        AduExcelInFata                          ' v3.79: in Tichete Edge e deasupra: intrebarea s-ar ascunde in spatele lui
        If MsgBox("Formularul are completate si randuri pe care pasii NU le scriu in SAP:" & avertizare & vbCrLf & vbCrLf & _
                  "Pasii au fost invatati pe un formular cu mai putine pozitii. Daca continui, randurile de mai sus nu ajung in SAP." & vbCrLf & _
                  "Continui oricum?", vbYesNo + vbDefaultButton2 + vbExclamation + vbSystemModal, "Robot SAP") <> vbYes Then
            VerificaFormular = False
        End If
    End If
End Function

' PT (v3.95, nota utilizatorului din 01.12.2026): formularul nu are PO (nici in Vertragsnummer H75, nici in Empfaenger
' CO-Objekt K35), iar comanda nu e ZLA8 / SAN. Se poate factura si asa: avertisment Da / Nu cu
' SablonLogica.SECUNDE_FARA_PO_PT; Da sau niciun clic = Purch. Order No. ramane gol; Nu = oprire inainte de SAP (in lista
' de tichete: tichetul se sare). La Continua de la un pas de dupa Purch. Order No. nu se mai intreaba.
Private Sub AvertizarePoLipsaPt(ByVal nrPas As String, ByVal problema As String, ByVal ruleaza As Boolean)
    Dim raspuns As Long
    Dim secunde As Long

    If ruleaza Then
        secunde = SablonLogica.SECUNDE_FARA_PO_PT
        AduExcelInFata
        raspuns = Tichete.IntrebareCuTimp(SablonLogica.MesajPoLipsaPt(Sabloane.CombinatiePt(), problema, secunde), _
                                           "Robot SAP - formular fara PO", secunde)
        If raspuns = vbNo Then
            Err.Raise ERR_CONFIG, "Flux", "Formularul nu are PO (pasul " & nrPas & ": " & problema & "). Ai ales Nu la " & _
                      "avertisment: tichetul nu a intrat in SAP."
        End If
        Jurnal.Scrie "Formular", "fara PO (pasul " & nrPas & ": " & problema & "): " & _
                     IIf(raspuns = vbYes, "ai ales Da", "niciun clic in " & secunde & " s") & " -> Purch. Order No. ramane gol"
    End If
    Sabloane.AcceptaPoLipsaPt
End Sub

' Conditia unui pas DACA e goala in formular? Un camp care nu exista in formular e o problema
' (nu se sare in tacere: de ex. un nume de camp scris gresit).
Private Function ConditieGoala(ByVal valoare As String, ByRef problema As String) As Boolean
    Dim s As String

    problema = ""
    On Error GoTo Esec
    s = Trim$(Sabloane.InlocuiesteCampuri(TokeniIntercompany(valoare)))
    ConditieGoala = (Len(s) = 0)
    Exit Function
Esec:
    problema = Err.Description
End Function

' Pasi care au creat documente fara ca robotul sa le citeasca numerele (fara export):
' un rand in Rezultate, ca fisierul sa apara ca procesat (protectie la rulari duble).
Private Sub ScrieCreateFaraNumar()
    Dim tip As Variant

    If mDryRun Then Exit Sub
    For Each tip In Array("COMANDA", "FACTURA")
        If InStr(mCreate, ";" & tip & ";") > 0 And InStr(mCitite, ";" & tip & ";") = 0 Then
            If Len(mTichet) > 0 And mSistem = "EP1" Then
                ScrieRezultatSigur "DE VERIFICAT", "Verifica in SAP daca s-a postat factura EP1. Numarul nu a fost citit."
            Else
                ScrieRezultatSigur CStr(tip), "creat in SAP (" & mSistem & "); numarul il vezi in SAP"
            End If
        End If
    Next tip
End Sub

' Utilizatorul a renuntat inainte de pornire.
Private Sub Renunta()
    mRuleaza = False
    Energie.StopRulare                              ' v4.01
    SapServer.StopRulare                            ' v4.03
    CutieNeagra.Elibereaza                          ' v4.02
    TerminaPasCuPas
    Interfata.StareFinala "Rulare anulata inainte de pornire.", False
End Sub

' ---------------------------------------------------------------------
'  Ce pasi ruleaza: activi si din blocuri nesarite.
' ---------------------------------------------------------------------
Private Function DeRulat(ByRef v As Variant, ByVal r As Long, ByVal sarite As String) As Boolean
    If Len(Trim$(CStr(v(r, P_NR)))) = 0 Then Exit Function
    If Not EditorPasi.EsteActiv(v, r) Then Exit Function
    If EditorPasi.InLista(CStr(v(r, P_BLOC)), sarite) Then Exit Function
    DeRulat = True
End Function

Private Function NumarPasiDeRulat(ByRef v As Variant, ByVal sarite As String, Optional ByVal deLa As Long = 1) As Long
    Dim r As Long

    For r = deLa To UBound(v, 1)
        If DeRulat(v, r, sarite) Then NumarPasiDeRulat = NumarPasiDeRulat + 1
    Next r
End Function

' Blocul fiecarui pas de rulat, de la randul deLa, unite cu vbLf (bara pe blocuri a Panoului; cate un rand pe pas).
Private Function ListaBlocuriDeRulat(ByRef v As Variant, ByVal sarite As String, ByVal deLa As Long) As String
    Dim r As Long, n As Long
    Dim s As String

    For r = deLa To UBound(v, 1)
        If DeRulat(v, r, sarite) Then
            If n > 0 Then s = s & vbLf
            s = s & Trim$(CStr(v(r, P_BLOC)))
            n = n + 1
        End If
    Next r
    ListaBlocuriDeRulat = s
End Function

' ---------------------------------------------------------------------
'  Un pas.
' ---------------------------------------------------------------------
Private Sub ExecutaPas(ByVal fer As String, ByVal titlu As String, ByVal act As String, _
                       ByVal valoare As String, ByVal timeoutSec As Double, ByVal pas As String)
    Dim h As LongPtr
    Dim text As String, descriere As String, stare As String
    Dim faraPauza As Boolean, tastat As Boolean
    Dim liniste As Long, rezerva As Long, plafonCuCursor As Long
    Dim gasire As String, popupAsteptat As String, motivScb As String, blocFaraScb As String
    Dim tAsteptare As Double
    Dim minPx As Long                                           ' v4.12
    Dim mailOdata As Boolean, mailPana As Date                  ' v4.05

    ' dupa un ASTEAPTA_SCHIMBARE reusit, ecranul e deja asezat: fara PauzaPasMs
    faraPauza = mDupaLiniste
    mDupaLiniste = False

    Select Case act
        Case "TASTE"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"))
            text = Trim$(valoare)
            If InStr(text, "{") > 0 Then text = Trim$(Rezolva(text))
            Jurnal.Scrie pas, SapNavigare.DescriereAsezare(), text
            mUltimeleTaste = UCase$(text)
            Tastatura.ApasaTaste text, h
            descriere = Tastatura.DescriereUrmatorul()
            If Len(descriere) > 0 Then Jurnal.Scrie pas, "URMATORUL: " & descriere

        Case "TASTE_DACA_APARE"
            ' fereastra optionala (de ex. un popup care apare doar la unii clienti)
            If timeoutSec <= 0 Then timeoutSec = Val(Setari.CfgOptional("TimeoutPopupOptionalSec", "5"))
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"), True)
            If h = 0 Then
                Jurnal.Scrie pas, "fereastra '" & titlu & "' nu a aparut in " & timeoutSec & " s: sar peste pas (e optional)" & _
                                  IIf(fer = "POPUP", "; sar si pasii imediat urmatori de pe ea", "")
                mRezPas = "sarit: fereastra optionala nu a aparut"
                If fer = "POPUP" Then mPopupLipsa = titlu
            ElseIf Len(Trim$(valoare)) = 0 Then
                ' fara taste: doar asteapta fereastra optionala; pasii urmatori de pe ea ruleaza
                Jurnal.Scrie pas, "fereastra optionala a aparut  |  " & SapNavigare.DescriereAsezare()
                mRezPas = "fereastra optionala a aparut"
            Else
                Jurnal.Scrie pas, "fereastra optionala a aparut  |  " & SapNavigare.DescriereAsezare(), Trim$(valoare)
                mUltimeleTaste = UCase$(Trim$(valoare))
                Tastatura.ApasaTaste Trim$(valoare), h
                mRezPas = "fereastra optionala a aparut"
            End If

        Case "CITESTE"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"))
            If UCase$(Trim$(valoare)) = "TICHET" Then
                CitesteTichet h, pas
            Else
                CitesteNumar UCase$(Trim$(valoare)), h, pas
            End If

        Case "ASTEAPTA_FISIER"
            AsteaptaFisierDescarcat timeoutSec, pas

        Case "TICHET_DESCHIDE"
            DeschideTichet pas

        Case "TICHET_INCHIDE"
            InchideTichetul valoare, pas

        Case "CREDIT_LIMIT"
            ' EP1 Spares: suma neaprobata -> F-22 parasit fara Save, tichetul pe Awaiting Info, oprire
            If Ep1.CreditLimit(Trim$(valoare), pas) Then
                If mDryRun Then
                    Jurnal.Scrie pas, "Test: as pune tichetul " & mTichet & " pe Awaiting Info (Amount not approved yet. Waiting for approval)"
                Else
                    stare = AwaitingInfoSigur("Amount not approved yet. Waiting for approval", pas)
                    ScrieRezultatSigur "CREDIT LIMIT", mTichet
                End If
                Err.Raise ERR_OPRIRE, "Flux", "Suma neaprobata (credit limit) la tichetul " & mTichet & ": factura NU s-a creat, " & _
                          "SAP e inapoi la SAP Easy Access. " & IIf(mDryRun, "(Test: tichetul nu s-a schimbat.)", stare)
            End If

        Case "FACTURA_MAIL"
            ' v4.05: modul cerut de AmanaFacturaMail / TerminaAmanat se foloseste o data (o eroare nu-l lasa pentru alt pas)
            mailOdata = mMailOdata
            mailPana = mMailLimita
            mMailOdata = False
            mMailLimita = 0
            mMailLipsa = (Len(Ep1.FacturaDinMail(PrimaFactura(Rezolva(valoare)), DosarTichetRulare(), mCale, pas, mailOdata, mailPana)) = 0)

        Case "BINDER_FINAL"
            VerificaContinuareIc pas                    ' v3.85
            If mIcNr > 1 Then
                ' v3.85: intercompany cu mai multe formulare: fiecare cu factura lui in C3, un singur binder
                VerificaFacturiIc
                Ep1.BinderFinalIc mIcCale, mIcNume, mIcFactura, mIcNr, PrimaFactura(Rezolva(valoare)), mTichet, DosarTichetRulare(), pas
            Else
                Ep1.BinderFinal PrimaFactura(Rezolva(valoare)), mTichet, DosarTichetRulare(), mCale, pas
            End If

        Case "FORMULAR_URMATOR"
            FormularUrmator pas

        Case "VERIFICA"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"))
            VerificaCamp h, valoare, pas

        Case "ASTEAPTA_LISTA"
            AsteaptaListaIstoric CLng(Val(valoare)), pas

        Case "DACA"
            ' conditie: gol = pasii urmatori din acelasi bloc se sar
            text = Trim$(Rezolva(valoare))
            If Len(text) = 0 Then
                mSarBloc = mBlocCurent
                motivScb = ""
                If InStr(1, valoare, "|SCB_PT}", vbTextCompare) > 0 Then motivScb = Sabloane.MotivFaraScbPtCurent()
                If Len(motivScb) > 0 Then
                    ' v4.06 / v4.07: formularul poate avea SCB, dar robotul nu-l scrie (ZLA3 / SRD, clientii fara SCB)
                    Jurnal.Scrie pas, "DACA " & valoare & ": " & motivScb & " -> sar pasii urmatori din blocul '" & mBlocCurent & "'"
                Else
                    Jurnal.Scrie pas, "DACA " & valoare & ": gol in formular -> sar pasii urmatori din blocul '" & mBlocCurent & "'"
                End If
                mRezPas = "conditie goala: blocul " & mBlocCurent & " se sare"
            Else
                Jurnal.Scrie pas, "DACA " & valoare & " = " & Left$(text, 60) & " -> blocul '" & mBlocCurent & "' ruleaza"
                mRezPas = "conditie completata: blocul " & mBlocCurent & " ruleaza"
            End If

        Case "TEXT"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"))
            text = Rezolva(valoare)
            If InStr(1, valoare, "{F:AG-Nr", vbTextCompare) > 0 Then mClientCurent = Trim$(text)     ' v3.77: Sold-to
            If Len(text) = 0 And InStr(1, valoare, "|PO_OPTIONAL_PT}", vbTextCompare) > 0 Then
                Jurnal.Scrie pas, "fara valoare pentru Purch. Order No. la vanzarea PT"
                Exit Sub
            End If
            descriere = SapNavigare.DescriereAsezare()
            descriere = "text: " & Left$(Replace(text, vbCrLf, " | "), 120) & _
                        IIf(InStr(valoare, "{F:") > 0, "  (" & Left$(valoare, 80) & ")", "") & _
                        IIf(Len(descriere) > 0, "  |  " & descriere, "")
            tastat = False
            If TextDeTastat(text) Then
                ' litera cu litera, fara clipboard: Excel nu asteapta dupa alte programe
                Jurnal.Scrie pas, descriere, "(tastat)"
                tastat = Tastatura.TasteazaText(text, h)
                If Not tastat Then Jurnal.Scrie pas, "Windows nu accepta aici tastarea directa: lipesc textul prin clipboard"
            End If
            If Not tastat Then
                Clipboard.Pune text
                Jurnal.Scrie pas, descriere, "CTRL+V"
                Tastatura.ApasaTaste "CTRL+V", h
            End If

        Case "ASTEAPTA"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, faraPauza, mPasulCreeaza, (fer = "POPUP"))
            descriere = SapNavigare.DescriereAsezare()
            Jurnal.Scrie pas, "fereastra a aparut" & IIf(Len(descriere) > 0, "  |  " & descriere, "")

        Case "CONFIRMA_COMANDA"
            h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer) & "|" & ClaseFereastra("POPUP"), _
                                              titlu & "|Approval Framework", timeoutSec, faraPauza, mPasulCreeaza, False)
            If SapNavigare.EstePopupAsteptat(h, "Approval Framework") Then
                TrateazaApprovalFramework h, pas
                Exit Sub
            End If
            descriere = SapNavigare.DescriereAsezare()
            Jurnal.Scrie pas, "fereastra a aparut" & IIf(Len(descriere) > 0, "  |  " & descriere, "")
            If Not mDryRun And Len(mTichet) > 0 Then
                If InStr(mCreate, ";COMANDA;") > 0 Or mDeLa > 0 Then
                    ScrieRezultat RezultateLogica.COMANDA_CONFIRMATA, "Ecranul de facturare confirma salvarea comenzii"
                End If
            End If

        Case "ASTEAPTA_SCHIMBARE"
            ParametriAsteptare valoare, liniste, rezerva, popupAsteptat, minPx, blocFaraScb
            If Len(popupAsteptat) > 0 Then
                ' Dupa validarea clientului PT, primul rezultat poate fi chiar popup-ul.
                If timeoutSec < 0 Then timeoutSec = Setari.CfgNum("TimeoutSec")
                tAsteptare = Cronometru()
                h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer) & "|" & ClaseFereastra("POPUP"), _
                                                 titlu & "|" & popupAsteptat, timeoutSec, True)
                If SapNavigare.EstePopupAsteptat(h, popupAsteptat) Then
                    Jurnal.Scrie pas, "a aparut " & popupAsteptat & " dupa validarea clientului"
                Else
                    timeoutSec = Application.Max(0, timeoutSec - (Cronometru() - tAsteptare))
                    stare = SapNavigare.AsteaptaSchimbare(h, liniste, 0, timeoutSec, descriere, liniste, popupAsteptat)
                    Jurnal.Scrie pas, descriere
                End If
            ElseIf Not Setari.CfgBoolOptional("AsteptareInteligenta", True) Then
                ' comutatorul din Config: inapoi la pauzele fixe
                Jurnal.Scrie pas, "AsteptareInteligenta = NU: pauza fixa " & IIf(rezerva > 0, rezerva, liniste) & " ms" & _
                                  IIf(minPx > 0, " (fara verificarea MIN " & minPx & " px)", "")
                PauzaFixa IIf(rezerva > 0, rezerva, liniste)
            Else
                ' fereastra o astept cat TimeoutSec; Timeout sec al pasului e pentru cat lucreaza SAP
                h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), titlu, timeoutSec, True)
                gasire = SapNavigare.DescriereGasire()
                ' Rezerva = pauza veche + PauzaPasMs al pasului urmator, adica exact cat astepta
                ' robotul inainte. Schimbarea se cauta pe toata durata asta; daca nu apare,
                ' timpul total ramane identic cu cel vechi.
                If rezerva > 0 Then rezerva = rezerva + Setari.CfgNum("PauzaPasMs")
                ' dupa crearea documentelor, mai multa liniste dupa clepsidra (1 s); in rest 0,5 s
                plafonCuCursor = IIf(mPasAnteriorCreeaza, 1000, 500)
                If fer = "POPUP" And liniste > plafonCuCursor Then plafonCuCursor = liniste
                ' v3.70: dupa un pas care creeaza facturi, rezerva nu decide "nimic": se asteapta cat Timeout sec al pasului
                stare = SapNavigare.AsteaptaSchimbare(h, liniste, rezerva, timeoutSec, descriere, plafonCuCursor, "", _
                                                      InterpretorLogica.DupaPasCuFacturi(mTipCreeazaAnterior))
                Jurnal.Scrie pas, IIf(Len(gasire) > 0, gasire & "  |  ", "") & descriere
                ' "liniste": SAP a terminat vizibil. "rezerva": s-a asteptat deja si PauzaPasMs.
                mDupaLiniste = (stare = "liniste" Or stare = "rezerva")
                ' v4.12: |MIN:<px> - tabul cerut s-a deschis? (|FARA_SCB: altfel comanda se reia fara SCB)
                If minPx > 0 Then VerificaSchimbareMinima h, stare, minPx, blocFaraScb, pas
                ' v3.70: dupa pasul care creeaza facturi (F9 in VF04) ecranul nu s-a schimbat deloc: SAP nu a
                ' facturat nimic, iar V.21 ar da facturile rularii de dinainte (AFC0004896, 25.11.2026)
                If InterpretorLogica.FacturareFaraEfect(mTipCreeazaAnterior, SapNavigare.UltimaAsteptareFaraSchimbare()) Then
                    Err.Raise ERR_CONFIG, "Flux", "Dupa pasul care creeaza facturi, ecranul SAP nu s-a schimbat deloc in " & _
                              IIf(timeoutSec < 0, Setari.CfgNum("TimeoutSec"), timeoutSec) & " s (Timeout sec al pasului): " & _
                              "probabil SAP nu a facturat nimic. Ma opresc inainte sa citesc facturi (V.21 ar da facturile " & _
                              "altei rulari). Verifica in SAP ce s-a facturat."
                End If
            End If

        Case "TASTE_PANA_LA"
            mUltimeleTaste = UCase$(Trim$(valoare))
            TastePanaLa fer, titlu, valoare, timeoutSec, pas, faraPauza

        Case "PAUZA"
            Jurnal.Scrie pas, "pauza " & Trim$(valoare) & " ms"
            PauzaFixa CDbl(valoare)

        Case "CLIPBOARD"
            text = Rezolva(valoare)
            Clipboard.Pune text
            Jurnal.Scrie pas, "in clipboard: " & Left$(Replace(text, vbCrLf, " | "), 120)

        Case "EXPORT"
            CitesteExport Rezolva(valoare), timeoutSec, pas
    End Select
End Sub

' ---------------------------------------------------------------------
'  PT: Approval Framework: Notification dupa ALT+S B (Sales document > Billing),
'  la clientii cu blocaj (de ex. pret schimbat manual, CheckConf
'  0060_EXT_ITM_MANUAL_PRICE_CHANGE). Fereastra se inchide (comanda se
'  salveaza), apoi numarul comenzii, inapoi la SAP Easy Access, in Log si
'  Rezultate: clientul necesita aprobare, tichet -> comanda. Fara facturare
'  si fara inchiderea tichetului; in lista trece la urmatorul tichet, iar
'  raportul final arata separat tichetele la care ceri aprobarea.
'  v4.09 (utilizatorul, 02.12.2026, AFC0008280): TAB ENTER inchide fereastra;
'  comanda blocata = VF01 ramane pe Create Billing Document (No billing
'  documents were generated). Atunci numarul comenzii vine din VF01 (Ctrl+A,
'  Ctrl+C), iar tichetul primeste Sales Order Numbers, comentariul
'  "<comanda> please unblock order / ..." si Mark as Awaiting Info (v4.10; in
'  v4.09 Request Info).
' ---------------------------------------------------------------------
Private Sub TrateazaApprovalFramework(ByVal hPopup As LongPtr, ByVal pas As String)
    Dim nrComanda As String, mesaj As String, altTichet As String, ecran As String, detaliu As String
    Dim hSap As LongPtr
    Dim blocat As Boolean, tichetOk As Boolean

    Jurnal.Scrie pas, "Approval Framework: Notification aparut" & IIf(Len(mClientCurent) > 0, " (client " & mClientCurent & ")", "") & _
                      " -> TAB ENTER (bifa verde) pana se inchide (comanda cere aprobare; nu facturez, nu inchid tichetul)", "TAB ENTER"
    hSap = TreciDeApprovalFramework(hPopup, pas)
    ecran = InterpretorLogica.EcranDupaApproval(TitluFereastra(hSap))
    blocat = (ecran = InterpretorLogica.DUPA_APPROVAL_BLOCAT)
    If blocat Then
        Jurnal.Scrie pas, "Approval Framework: SAP e pe '" & TitluFereastra(hSap) & "' (VF01 nu a facturat): comanda blocata"
        nrComanda = CitesteComandaDinVf01(hSap, pas)
    ElseIf ecran = InterpretorLogica.DUPA_APPROVAL_FACTURARE Then
        Jurnal.Scrie pas, "Approval Framework: SAP a deschis facturarea ('" & TitluFereastra(hSap) & "'); nu facturez, ca pana acum"
    End If
    If Len(nrComanda) = 0 Then nrComanda = CitesteComandaDinVa03(hSap, pas)
    If Len(nrComanda) > 0 Then
        altTichet = RezultateLogica.TichetCuComanda(RanduriRezultate(), nrComanda, mTichet)
        If Len(altTichet) > 0 Then
            Jurnal.Scrie pas, "Approval Framework: SAP arata comanda " & nrComanda & ", care in Rezultate e a tichetului " & _
                              altTichet & ": comanda acestui tichet probabil NU s-a salvat"
        End If
    End If
    IntoarceLaEasyAccessDupaUnblock pas

    If Len(altTichet) > 0 Then
        mesaj = "Approval Framework la tichetul " & mTichet & IIf(Len(mClientCurent) > 0, " (client " & mClientCurent & ")", "") & _
                ": SAP arata comanda " & nrComanda & ", care e a tichetului " & altTichet & ". Comanda acestui tichet " & _
                "probabil NU s-a salvat: verifica in SAP (VA05 dupa client) inainte de orice reluare."
        nrComanda = ""
    ElseIf blocat Then
        tichetOk = CereInfoTichetSigur(nrComanda, detaliu, pas)
        mesaj = RezultateLogica.MesajComandaBlocata(nrComanda, mTichet, mClientCurent, tichetOk, detaliu)
    Else
        mesaj = RezultateLogica.MesajDoarComandaUnblock(nrComanda, mTichet, mClientCurent)
    End If
    mAprobare = RezultateLogica.LinieAprobare(mTichet, nrComanda, mClientCurent) & IIf(Len(altTichet) > 0, " - DE VERIFICAT in SAP", "")
    If blocat And Len(altTichet) = 0 And Len(mTichet) > 0 Then
        mAprobare = mAprobare & IIf(tichetOk, " - Awaiting Info", " - Mark as Awaiting Info de facut de mana")
    End If
    If InStr(mCitite, ";COMANDA;") = 0 Then mCitite = mCitite & "COMANDA;"
    If Not mDryRun Then
        If Len(nrComanda) > 0 Then
            mComenzi = mComenzi & IIf(Len(mComenzi) > 0, vbCrLf, "") & nrComanda
            ScrieRezultat "COMANDA", nrComanda
        ElseIf Len(altTichet) = 0 Then
            If Len(mTichet) > 0 Then ScrieRezultat RezultateLogica.COMANDA_CONFIRMATA, "Comanda salvata in SAP (needs unblock - Approval Framework)"
            ScrieRezultat "COMANDA", "creat in SAP (needs unblock)"
        End If
        ScrieRezultat "DE VERIFICAT", mesaj
    End If
    Jurnal.Scrie pas, mesaj
    mRezPas = mesaj
    mMesajUnblock = mesaj
End Sub

' v3.77: Approval Framework: Notification pana dispare (AFC0007883, 30.11.2026: dupa un singur ENTER fereastra a
' ramas deschisa si robotul a asteptat degeaba). Inainte de taste asteapta ca SAP sa termine (fara clepsidra); dupa
' ele, cel mult 4 s sa se inchida. v4.09: prima apasare pe o fereastra e TAB ENTER (TAB duce focusul pe bifa verde),
' urmatoarele doar ENTER; aceeasi fereastra primeste cel mult 3, iar o fereastra Approval Framework noua (alta
' verificare) o ia de la TAB ENTER, cel mult 6 in total. Intoarce fereastra principala SAP de dupa
' (AsteaptaSapDupaApproval). Alt popup sau fereastra care nu se inchide = oprire cu mesaj (comanda poate fi deja
' salvata: lista se opreste la acest tichet).
Private Function TreciDeApprovalFramework(ByVal hPopup As LongPtr, ByVal pas As String) As LongPtr
    Dim h As LongPtr, hNou As LongPtr
    Dim apasari As Long, peAceeasi As Long
    Dim t0 As Double
    Dim taste As String

    h = hPopup
    Do
        t0 = Cronometru()
        Do While SapNavigare.ClepsidraPeFereastra(h) And Cronometru() - t0 < 5
            Tastatura.VerificaOprire
            PompaMesaje
            Sleep 100
        Loop
        PauzaFixa 300
        apasari = apasari + 1
        peAceeasi = peAceeasi + 1
        taste = InterpretorLogica.TasteApprovalFramework(peAceeasi)
        Tastatura.ApasaTaste taste, h
        ' fereastra se inchide: in fata vine alta (sau nicio fereastra, cat lucreaza SAP)
        t0 = Cronometru()
        Do
            Tastatura.VerificaOprire
            PompaMesaje
            Sleep 100
            hNou = SapNavigare.FereastraDinFata()
            If hNou <> h Or IsWindowVisible(h) = 0 Then Exit Do
        Loop While Cronometru() - t0 < 4
        If hNou = h And IsWindowVisible(h) <> 0 Then
            Jurnal.Scrie pas, "Approval Framework: dupa " & taste & " (apasarea " & apasari & ") fereastra e tot deschisa"
            If peAceeasi >= 3 Then
                Err.Raise ERR_FEREASTRA, "Flux", "Fereastra Approval Framework: Notification nu s-a inchis dupa " & peAceeasi & _
                          " apasari (TAB ENTER, apoi ENTER). Apas-o tu (bifa verde), apoi verifica in SAP daca s-a salvat comanda" & _
                          IIf(Len(mClientCurent) > 0, " (clientul " & mClientCurent & " cere aprobare)", "") & "."
            End If
        Else
            ' SAP lucreaza (salveaza comanda, apoi VF01): astept ecranul de facturare sau inca un popup
            hNou = AsteaptaSapDupaApproval(pas)
            If hNou = 0 Then
                Err.Raise ERR_TIMEOUT, "Flux", "Dupa Approval Framework (" & taste & "), SAP nu a revenit in 60 s. Verifica in SAP daca s-a salvat comanda."
            End If
            If SapNavigare.EstePopupAsteptat(hNou, "Approval Framework") Then
                If hNou <> h Then
                    Jurnal.Scrie pas, "Approval Framework: inca o fereastra (alta verificare) -> TAB ENTER"
                    peAceeasi = 0
                Else
                    Jurnal.Scrie pas, "Approval Framework: fereastra e tot deschisa (era in spatele altei ferestre) -> ENTER"
                End If
                h = hNou
            ElseIf InStr(1, "|" & ClaseFereastra("POPUP") & "|", "|" & ClasaFereastra(hNou) & "|", vbTextCompare) > 0 Then
                Err.Raise ERR_FEREASTRA, "Flux", "Dupa Approval Framework a aparut fereastra '" & TitluFereastra(hNou) & _
                          "'. Nu stiu ce sa apas aici: inchide-o tu si verifica in SAP daca s-a salvat comanda."
            Else
                Jurnal.Scrie pas, "Approval Framework inchis dupa " & apasari & " apasari (ultima: " & taste & "); SAP: " & TitluFereastra(hNou)
                TreciDeApprovalFramework = hNou
                Exit Function
            End If
        End If
        If apasari >= 6 Then
            Err.Raise ERR_FEREASTRA, "Flux", "Approval Framework: am apasat de " & apasari & " ori (TAB ENTER / ENTER) si SAP tot arata " & _
                      "ferestre Approval Framework. Verifica in SAP daca s-a salvat comanda."
        End If
    Loop
End Function

' v4.09: dupa Approval Framework, SAP salveaza comanda si incearca facturarea (VF01). Fereastra SAP Logon poate veni in
' fata (AFC0008280, 02.12.2026: robotul s-a oprit la 'SAP Logon 800'): o trec inapoi pe sesiunea SAP. Intoarce: un popup
' (asezat 0,5 s), ecranul VF01 (Create Billing Document / Overview of Billing Items, fara clepsidra, acelasi 1 s: SAP poate
' trece scurt prin ecranul de start), sau dupa 60 s ultima fereastra SAP vazuta (0 = niciuna).
Private Function AsteaptaSapDupaApproval(ByVal pas As String) As LongPtr
    Dim f As LongPtr, candidat As LongPtr, ultimSap As LongPtr
    Dim t0 As Double, tAdus As Double, tCandidat As Double
    Dim titlu As String, titluCandidat As String, clasa As String
    Dim logonVazut As Boolean

    t0 = Cronometru()
    tAdus = -10
    Do
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 100
        f = SapNavigare.FereastraDinFata()
        titlu = ""
        clasa = ""
        If f <> 0 Then
            titlu = TitluFereastra(f)
            clasa = ClasaFereastra(f)
        End If
        If Len(titlu) = 0 Then
            candidat = 0
        ElseIf InterpretorLogica.EsteTitluSapLogon(titlu) Then
            candidat = 0
            If Not logonVazut Then Jurnal.Scrie pas, "Approval Framework: '" & titlu & "' a venit in fata: aduc inapoi fereastra SAP"
            logonVazut = True
            If Cronometru() - tAdus > 1 Then
                tAdus = Cronometru()
                AduSapInapoiDupaLogon
            End If
        Else
            If f <> candidat Or titlu <> titluCandidat Then
                candidat = f
                titluCandidat = titlu
                tCandidat = Cronometru()
            End If
            If InStr(1, "|" & ClaseFereastra("POPUP") & "|", "|" & clasa & "|", vbTextCompare) > 0 Then
                If Cronometru() - tCandidat >= 0.5 Then
                    AsteaptaSapDupaApproval = f
                    Exit Function
                End If
            ElseIf InStr(1, "|" & ClaseFereastra("SAP") & "|", "|" & clasa & "|", vbTextCompare) > 0 Then
                ultimSap = f
                If Len(InterpretorLogica.EcranDupaApproval(titlu)) > 0 And Cronometru() - tCandidat >= 1 Then
                    If Not SapNavigare.ClepsidraPeFereastra(f) Then
                        If logonVazut Then Jurnal.Scrie pas, "Approval Framework: fereastra SAP e iar in fata: " & titlu
                        AsteaptaSapDupaApproval = f
                        Exit Function
                    End If
                End If
            End If
        End If
        If Cronometru() - t0 > 60 Then
            If ultimSap <> 0 Then Jurnal.Scrie pas, "Approval Framework: dupa 60 s SAP e pe '" & TitluFereastra(ultimSap) & "', nu pe VF01"
            AsteaptaSapDupaApproval = ultimSap
            Exit Function
        End If
    Loop
End Function

' v4.09: sesiunea SAP (sau popup-ul ei deschis) inapoi in fata, peste SAP Logon. O incercare nereusita nu opreste nimic:
' AsteaptaSapDupaApproval mai incearca peste o secunda.
Private Sub AduSapInapoiDupaLogon()
    On Error Resume Next
    SapNavigare.ActiveazaSapCuPopup
    Err.Clear
End Sub

' v4.09: comanda blocata: VF01 (Create Billing Document) arata comanda la Docs to be processed; Ctrl+A, Ctrl+C o copiaza
' (cum face utilizatorul). "" = nu am putut citi (atunci se citeste din /nVA03).
Private Function CitesteComandaDinVf01(ByVal h As LongPtr, ByVal pas As String) As String
    Dim s As String, nr As String
    Dim t0 As Double

    t0 = Cronometru()
    Do While SapNavigare.ClepsidraPeFereastra(h) And Cronometru() - t0 < 5
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 100
    Loop
    On Error GoTo Esec
    If Not GolesteClipboardSigur() Then Exit Function
    Tastatura.ApasaTaste "CTRL+A CTRL+C", h
    s = TextClipboardSigur(3)
    nr = Trim$(Replace(Replace(s, vbCr, ""), vbLf, ""))
    ' doar un numar intreg (comenzile PT au 8 cifre): o data sau alt camp copiat nu e luat drept comanda
    If Len(nr) >= 6 And Len(nr) <= 12 And Not (nr Like "*[!0-9]*") Then
        CitesteComandaDinVf01 = nr
        Jurnal.Scrie pas, "COMANDA citita din VF01 (Create Billing Document, comanda blocata): " & nr
    Else
        Jurnal.Scrie pas, "Approval Framework: nu am putut citi comanda din VF01 (" & _
                          IIf(Len(s) = 0, "camp gol", "'" & Left$(s, 40) & "'") & "): o citesc din /nVA03"
    End If
    Exit Function
Esec:
    Jurnal.Scrie pas, "Approval Framework: eroare la citirea comenzii din VF01 (o citesc din /nVA03): " & Err.Description
End Function

' v4.09: comanda blocata: tichetul pe Awaiting Info (Tichete.CereInfoComandaBlocata: Sales Order Numbers, comentariul din
' Config UnblockComentariu, Mark as Awaiting Info). Nu ridica erori: True = gata; altfel detaliu spune de ce nu (ajunge in mesaj si
' in Rezultate). Fara tichet sau fara numarul comenzii nu scrie nimic. Dupa: pagina Home, SAP se aduce din nou in fata.
Private Function CereInfoTichetSigur(ByVal nrComanda As String, ByRef detaliu As String, ByVal pas As String) As Boolean
    Dim comentariu As String

    detaliu = ""
    If Len(mTichet) = 0 Then Exit Function
    If Len(nrComanda) = 0 Then
        detaliu = "nu am citit numarul comenzii"
        Exit Function
    End If
    comentariu = BrowserLogica.TextComentariuUnblock(Setari.CfgOptional("UnblockComentariu", BrowserLogica.COMENTARIU_UNBLOCK_IMPLICIT), nrComanda)
    If mDryRun Then
        detaliu = "Test: nu am scris nimic; in Real: Sales Order Numbers " & nrComanda & ", comentariul '" & comentariu & "', Mark as Awaiting Info"
        Jurnal.Scrie pas, detaliu
        Exit Function
    End If
    If Setari.CfgBoolOptional("ConfirmaTichet", True) Then
        AduExcelInFata
        If MsgBox("Comanda " & nrComanda & " e blocata (Approval Framework). Pun tichetul " & mTichet & " pe Awaiting Info " & _
                  "(Mark as Awaiting Info), cu Sales Order Numbers " & nrComanda & " si comentariul:" & vbCrLf & comentariu & vbCrLf & vbCrLf & _
                  "Continui?", vbYesNo + vbDefaultButton2 + vbQuestion + vbSystemModal, "Robot SAP") <> vbYes Then
            detaliu = "nu ai confirmat"
            Exit Function
        End If
    End If
    On Error GoTo Esec
    If Len(mTichetSysId) = 0 Then
        Interfata.Stare "Tichete: caut tichetul " & mTichet & "..."
        Browser.Porneste
        mTichetSysId = Tichete.SysIdDupaNumar(mTichet)
    End If
    Interfata.Stare "Tichet " & mTichet & ": Sales Order Numbers " & nrComanda & ", Mark as Awaiting Info..."
    Tichete.CereInfoComandaBlocata mTichetSysId, mTichet, nrComanda, comentariu
    CereInfoTichetSigur = True
Final:
    On Error Resume Next
    Browser.Deschide Browser.Adresa() & "/now/cwf/agent/home"
    mSapActivat = False
    Exit Function
Esec:
    detaliu = Left$(Err.Description, 300)
    Jurnal.Scrie pas, "Mark as Awaiting Info la tichetul " & mTichet & " nereusit: " & detaliu
    Resume Final
End Function

Private Function CitesteComandaDinVa03(ByVal hSap As LongPtr, ByVal pas As String) As String
    Dim hVa03 As LongPtr
    Dim s As String, nr As String

    On Error GoTo Esec
    Tastatura.ApasaTaste "CTRL+/", hSap
    PauzaFixa 300
    Clipboard.Pune "/nVA03"
    Tastatura.ApasaTaste "CTRL+V", hSap
    PauzaFixa 150
    Tastatura.ApasaTaste "ENTER", hSap
    hVa03 = SapNavigare.AsteaptaFereastra(ClaseFereastra("SAP"), "Display Sales Order", 15, False, False, False, True)
    If hVa03 = 0 Then
        Jurnal.Scrie pas, "Approval Framework: nu s-a deschis Display Sales Order (/nVA03) pentru citirea numarului comenzii"
        Exit Function
    End If
    If Not GolesteClipboardSigur() Then Exit Function
    Tastatura.ApasaTaste "CTRL+A CTRL+C", hVa03
    s = TextClipboardSigur(3)
    nr = SablonLogica.CelMaiLungNumar(s)
    If Len(nr) >= 4 Then
        CitesteComandaDinVa03 = nr
        Jurnal.Scrie pas, "COMANDA citita din SAP (/nVA03, needs unblock): " & nr
    Else
        Jurnal.Scrie pas, "Approval Framework: nu am putut citi numarul comenzii din /nVA03 (" & _
                          IIf(Len(s) = 0, "camp gol", "'" & Left$(s, 40) & "'") & ")"
    End If
    Exit Function
Esec:
    Jurnal.Scrie pas, "Approval Framework: eroare la citirea numarului comenzii din /nVA03: " & Err.Description
End Function

Private Sub IntoarceLaEasyAccessDupaUnblock(ByVal pas As String)
    Dim hSap As LongPtr

    On Error GoTo Fallback
    TastePanaLa "SAP", "SAP Easy Access", "F3|4", 15, pas, False
    Exit Sub
Fallback:
    On Error Resume Next
    hSap = SapNavigare.AsteaptaFereastra(ClaseFereastra("SAP"), "", 3, True, False, False, True)
    If hSap <> 0 Then
        Tastatura.ApasaTaste "CTRL+/", hSap
        PauzaFixa 300
        Clipboard.Pune "/n"
        Tastatura.ApasaTaste "CTRL+V", hSap
        PauzaFixa 150
        Tastatura.ApasaTaste "ENTER", hSap
        SapNavigare.AsteaptaFereastra ClaseFereastra("SAP"), "SAP Easy Access", 10, False, False, False, True
    End If
End Sub

' ---------------------------------------------------------------------
'  CITESTE: numarul documentului creat. Dupa creare, SAP propune numarul
'  in campul de start al tranzactiilor de modificare/afisare (VF02, VA03):
'  Ctrl+A, Ctrl+C il copiaza. Numarul ajunge in Rezultate (si in
'  {FACTURI} / {COMENZI} pentru pasii urmatori). Daca nu se poate citi,
'  robotul noteaza asta si merge mai departe (documentul e deja creat).
' ---------------------------------------------------------------------
Private Sub CitesteNumar(ByVal tip As String, ByVal h As LongPtr, ByVal pas As String)
    Dim s As String, nr As String

    If Not GolesteClipboardSigur() Then
        NumarNecitit tip, pas, "clipboardul era ocupat de alt program"
        Exit Sub
    End If
    ' CTRL+A: tot campul (SAP il selecteaza de obicei singur, dar nu mereu)
    Tastatura.ApasaTaste "CTRL+A CTRL+C", h
    s = TextClipboardSigur(3)
    nr = SablonLogica.CelMaiLungNumar(s)
    If Len(nr) < 4 Then
        NumarNecitit tip, pas, IIf(Len(s) = 0, "campul era gol", "in camp era '" & Left$(s, 40) & "'")
        Exit Sub
    End If
    VerificaDocumentAltTichet tip, nr, pas         ' v3.79: numarul propus de SAP poate fi al tichetului anterior
    ' v3.85: intercompany cu mai multe formulare: FB03 propune factura formularului de dinainte = postarea n-a mers
    If tip = "FACTURA" And mIcNr > 1 And Len(mFacturi) > 0 Then
        If InStr(vbCrLf & mFacturi & vbCrLf, vbCrLf & nr & vbCrLf) > 0 Then
            Err.Raise ERR_CONFIG, "Flux", "FB03 propune din nou factura " & nr & ", a unui formular de dinainte: factura " & _
                      "formularului " & mIcIdx & " (" & mIcNume(mIcIdx) & ") probabil nu s-a postat. Verifica in SAP; " & _
                      "facturile de pana acum: " & Replace(mFacturi, vbCrLf, ", ") & "."
        End If
    End If

    If tip = "FACTURA" Then
        mFacturi = mFacturi & IIf(Len(mFacturi) > 0, vbCrLf, "") & nr
    Else
        mComenzi = mComenzi & IIf(Len(mComenzi) > 0, vbCrLf, "") & nr
    End If
    If InStr(mCitite, ";" & tip & ";") = 0 Then mCitite = mCitite & tip & ";"
    If mDryRun Then
        Jurnal.Scrie pas, "Test (DryRun): " & tip & " " & nr & " citita, dar nu o scriu in Rezultate"
    Else
        ScrieRezultat tip, nr
        Jurnal.Scrie pas, tip & " citita din SAP: " & nr
    End If
End Sub

' v3.79 (C1 din audit): in modul Real, cu tichet, un numar citit din SAP (CITESTE sau EXPORT) care e deja in Rezultate la
' alt tichet nu e documentul acestui tichet: dupa o salvare nereusita, VF02 / FB03 propun (si V.21 exporta) documentul
' de dinainte. Oprire inainte de inchiderea tichetului (documentCreat da DE VERIFICAT in Rezultate).
Private Sub VerificaDocumentAltTichet(ByVal tip As String, ByVal nr As String, ByVal pas As String)
    Dim altTichet As String

    If mDryRun Or Len(mTichet) = 0 Then Exit Sub
    altTichet = RezultateLogica.TichetCuDocument(RanduriRezultate(), tip, nr, mTichet)
    If Len(altTichet) = 0 Then Exit Sub
    Jurnal.Scrie pas, tip & " citita din SAP: " & nr & ", dar in Rezultate e a tichetului " & altTichet & ": nu o iau"
    Err.Raise ERR_CONFIG, "Flux", RezultateLogica.MesajDocumentAltTichet(tip, nr, altTichet, mTichet)
End Sub

Private Sub NumarNecitit(ByVal tip As String, ByVal pas As String, ByVal motiv As String)
    Jurnal.Scrie pas, "nu am putut citi numarul (" & tip & "): " & motiv & ". Merg mai departe; numarul il vezi in SAP."
End Sub

Private Function GolesteClipboardSigur() As Boolean
    On Error GoTo Esec
    Clipboard.Goleste
    GolesteClipboardSigur = True
Esec:
End Function

Private Function TextClipboardSigur(ByVal timeoutSec As Double) As String
    On Error Resume Next
    TextClipboardSigur = Clipboard.AsteaptaText(timeoutSec)
End Function

' ---------------------------------------------------------------------
'  TASTE_PANA_LA: apasa tastele (de obicei F3), asteapta inteligent si
'  verifica titlul; repeta pana cand fereastra din fata are titlul tinta.
'  Valoare = "taste" sau "taste|maxim" (de ex. "F3|4"). Titlu contine = tinta.
'  Un F3 pierdut se reapasa; nu apasa niciodata dupa ce a ajuns la tinta.
' ---------------------------------------------------------------------
Private Sub TastePanaLa(ByVal fer As String, ByVal tinta As String, ByVal valoare As String, _
                        ByVal timeoutSec As Double, ByVal pas As String, ByVal faraPauzaInitiala As Boolean)
    Dim parti() As String
    Dim taste As String, drum As String, stare As String, descriere As String
    Dim maxim As Long, n As Long
    Dim h As LongPtr
    Dim t0 As Double

    parti = Split(valoare, "|")
    taste = Trim$(parti(0))
    maxim = 5
    If UBound(parti) >= 1 Then maxim = CLng(Val(parti(1)))
    t0 = Cronometru()

    For n = 0 To maxim
        ' fereastra SAP din fata, oricare i-ar fi titlul (titlul se schimba pe drum)
        h = SapNavigare.AsteaptaFereastra(ClaseFereastra(fer), "", -1, (n > 0 Or faraPauzaInitiala), False, (fer = "POPUP"))
        If Potriveste(TitluFereastra(h), tinta, False) Then
            Jurnal.Scrie pas, "am ajuns la '" & tinta & "' dupa " & n & " x " & taste & " in " & _
                              Format$(Cronometru() - t0, "0.0") & " s" & IIf(Len(drum) > 0, " (" & Mid$(drum, 4) & ")", "")
            mDupaLiniste = (n > 0 And stare = "liniste")
            Exit Sub
        End If
        If n = maxim Then Exit For

        drum = drum & " > " & TitluScurt(TitluFereastra(h))
        SapNavigare.CereAmprenta True                      ' copia ecranului chiar inainte de tasta
        Tastatura.ApasaTaste taste, h
        ' daca SAP nu schimba nimic vizibil in 2,5 s, tasta s-a pierdut: o apas din nou
        stare = SapNavigare.AsteaptaSchimbare(h, 400, 2500, IIf(timeoutSec > 0, timeoutSec, Setari.CfgNum("TimeoutSec")), descriere)
    Next n

    Err.Raise ERR_FEREASTRA, "Flux", "Dupa " & maxim & " x " & taste & " nu am ajuns la '" & tinta & "'. Drum: " & _
              Mid$(drum, 4) & ". Acum este: " & DescrieFereastra(GetForegroundWindow())
End Sub

' "PHL(1)/011 Sales Order Creation Tool" -> "Sales Order Creation Tool"
Private Function TitluScurt(ByVal titlu As String) As String
    Dim p As Long

    p = InStr(titlu, " ")
    If p > 0 And InStr(Left$(titlu, p), "/") > 0 Then titlu = Mid$(titlu, p + 1)
    TitluScurt = titlu
End Function

' 154,3 secunde -> "2:34"
Private Function Durata(ByVal secunde As Double) As String
    Durata = CStr(Int(secunde / 60)) & ":" & Format$(Int(secunde) Mod 60, "00")
End Function

Private Sub PauzaFixa(ByVal ms As Double)
    Dim t0 As Double

    t0 = Cronometru()
    Do While (Cronometru() - t0) * 1000# < ms
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 50
    Loop
End Sub

' ASTEAPTA_SCHIMBARE: liniste[|rezerva] (ms), sau liniste|0|titlu popup (fara rezerva); v4.12: si |MIN:<px> si
' |FARA_SCB:<bloc> (RitmLogica.OptiuniAsteptare).
Private Sub ParametriAsteptare(ByVal valoare As String, ByRef liniste As Long, ByRef rezerva As Long, _
                               ByRef popupAsteptat As String, ByRef minPx As Long, ByRef blocFaraScb As String)
    If Not RitmLogica.OptiuniAsteptare(valoare, liniste, rezerva, popupAsteptat, minPx, blocFaraScb) Then
        Err.Raise ERR_CONFIG, "Flux", "ASTEAPTA_SCHIMBARE: valoarea '" & valoare & "' nu e liniste|rezerva (ms), " & _
                  "liniste|0|titlu popup sau liniste|rezerva|MIN:<pixeli>[|FARA_SCB:<bloc>]."
    End If
End Sub

' Actiunea urmatorului pas care chiar ruleaza (pentru amprenta ecranului).
Private Function UrmatoareaActiune(ByRef v As Variant, ByVal r As Long, ByVal sarite As String) As String
    Dim i As Long

    For i = r + 1 To UBound(v, 1)
        If DeRulat(v, i, sarite) Then
            UrmatoareaActiune = UCase$(Trim$(CStr(v(i, P_ACT))))
            Exit Function
        End If
    Next i
End Function

' Capul de tabel (randul 1) al unei foi, ca sir de texte (pana la ultima coloana folosita).
Private Function CapTabel(ByVal ws As Worksheet) As Variant
    Dim ultima As Long, c As Long
    Dim a() As String

    ultima = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    ReDim a(1 To ultima)
    For c = 1 To ultima
        a(c) = CStr(ws.Cells(1, c).Text)
    Next c
    CapTabel = a
End Function

' ---------------------------------------------------------------------
'  Citeste exportul pe care SAP l-a deschis in Excel, il inchide si
'  readuce SAP in prim-plan.   valoare = nume;coloana;COMENZI|FACTURI
' ---------------------------------------------------------------------
Private Sub CitesteExport(ByVal valoare As String, ByVal timeoutSec As Double, ByVal pas As String)
    Dim parti() As String
    Dim nume As String, col As String, variabila As String, tip As String
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim t0 As Double
    Dim gasit As String
    Dim ultim As Long, r As Long, n As Long
    Dim v As String, lista As String
    Dim valori As Variant, unu As Variant
    Dim cum As String
    Dim vazutAltExcel As Long
    Dim durata As Double, t As Double
    Dim nCol As Long, nColCli As Long
    Dim clienti As Variant, listaCli As String, ordonate As String

    parti = Split(valoare, ";")
    nume = Trim$(parti(0))
    col = Trim$(parti(1))
    variabila = UCase$(Trim$(parti(2)))
    If timeoutSec < 0 Then timeoutSec = Setari.CfgNum("TimeoutExportSec")

    t0 = Cronometru()
    Do
        Tastatura.VerificaOprire
        Set wb = CautaRegistru(nume)
        If Not wb Is Nothing Then
            cum = "deschis de SAP in acest Excel"
            Exit Do
        End If
        ' deschis de SAP intr-un ALT Excel: nu va aparea niciodata aici,
        ' deci nu mai astept degeaba tot TimeoutExportSec
        If DeschisInAltExcel(nume) Then
            vazutAltExcel = vazutAltExcel + 1
            If vazutAltExcel >= 2 Then
                cum = "deschis de SAP in alt Excel; citit de pe disc"
                Exit Do
            End If
        End If
        If Cronometru() - t0 > timeoutSec Then
            cum = "Excel nu l-a deschis in " & timeoutSec & " s; citit de pe disc"
            Exit Do
        End If
        PompaMesaje
        Sleep 100
    Loop

    If wb Is Nothing Then
        gasit = Dir(DosarExport() & "\" & nume & ".*")
        If Len(gasit) = 0 Then
            Err.Raise ERR_TIMEOUT, "Flux", "Nu gasesc exportul '" & nume & "' nici deschis in Excel, nici in " & DosarExport()
        End If
        Set wb = Application.Workbooks.Open(DosarExport() & "\" & gasit, , True)
    End If
    durata = Cronometru() - t0

    Set ws = wb.Worksheets(1)
    ' coloana: litera (B) sau numele din capul de tabel (de ex. SD Doc.)
    nCol = SablonLogica.ColoanaExport(col, CapTabel(ws))
    If nCol = 0 Then
        wb.Close SaveChanges:=False
        Err.Raise ERR_CONFIG, "Flux", "Exportul '" & nume & "' nu are coloana '" & col & "' in capul de tabel (randul 1)."
    End If
    ' a patra parte (doar la COMENZI): coloana clientului (Sold-to), pentru ordinea facturilor din VF04
    If UBound(parti) >= 3 And variabila = "COMENZI" Then
        nColCli = SablonLogica.ColoanaExport(Trim$(parti(3)), CapTabel(ws))
        If nColCli = 0 Then Jurnal.Scrie pas, "exportul nu are coloana clientului '" & Trim$(parti(3)) & "': facturile raman in ordinea din SAP"
    End If
    ultim = ws.Cells(ws.Rows.Count, nCol).End(xlUp).Row
    If ultim >= 2 Then
        valori = ws.Range(ws.Cells(2, nCol), ws.Cells(ultim, nCol)).Value   ' randul 1 este capul de tabel
        If nColCli > 0 Then clienti = ws.Range(ws.Cells(2, nColCli), ws.Cells(ultim, nColCli)).Value
        If Not IsArray(valori) Then
            ' un singur rand de date (de ex. o singura factura): Excel intoarce o valoare, nu un tabel
            unu = valori
            ReDim valori(1 To 1, 1 To 1)
            valori(1, 1) = unu
            If nColCli > 0 Then
                unu = clienti
                ReDim clienti(1 To 1, 1 To 1)
                clienti(1, 1) = unu
            End If
        End If
        For r = 1 To UBound(valori, 1)
            If IsError(valori(r, 1)) Then
                v = ""                              ' celula cu eroare (#N/A etc.): o sar
            Else
                v = Trim$(CStr(valori(r, 1)))
            End If
            If Len(v) > 0 Then
                If InStr(1, vbCrLf & lista & vbCrLf, vbCrLf & v & vbCrLf, vbBinaryCompare) = 0 Then
                    If Len(lista) > 0 Then lista = lista & vbCrLf
                    lista = lista & v
                    n = n + 1
                    If nColCli > 0 Then
                        If Len(listaCli) > 0 Or n > 1 Then listaCli = listaCli & vbCrLf
                        If Not IsError(clienti(r, 1)) Then listaCli = listaCli & Trim$(CStr(clienti(r, 1)))
                    End If
                End If
            End If
        Next r
    End If

    t = Cronometru()
    wb.Close SaveChanges:=False
    Jurnal.NotaLenta "inchiderea exportului in Excel", Cronometru() - t

    If n = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Exportul '" & nume & "' nu are nicio valoare in coloana " & col & "."
    End If
    ' v3.79: numerele exportate care sunt deja ale altui tichet in Rezultate (de ex. V.21 cu facturile rularii de dinainte)
    parti = Split(lista, vbCrLf)
    For r = LBound(parti) To UBound(parti)
        VerificaDocumentAltTichet IIf(variabila = "COMENZI", "COMANDA", "FACTURA"), parti(r), pas
    Next r

    If variabila = "COMENZI" Then
        mComenzi = lista
        mClientiComenzi = IIf(nColCli > 0, listaCli, "")
        tip = "COMANDA"
    Else
        ' in ordinea comenzilor: VF04 le-a facturat in ordinea client, apoi comanda
        If Len(mClientiComenzi) > 0 Then
            ordonate = SablonLogica.FacturiInOrdineaComenzilor(mComenzi, mClientiComenzi, lista)
            If Len(ordonate) > 0 Then
                lista = ordonate
                Jurnal.Scrie pas, "facturile in ordinea comenzilor: " & PerechiComandaFactura(mComenzi, lista)
            Else
                Jurnal.Scrie pas, "facturile raman in ordinea din SAP: " & n & " facturi pentru " & _
                                  (UBound(Split(mComenzi, vbCrLf)) + 1) & " comenzi (nu e cate o factura pe comanda)"
            End If
        End If
        mFacturi = lista
        tip = "FACTURA"
    End If
    If InStr(mCitite, ";" & tip & ";") = 0 Then mCitite = mCitite & tip & ";"

    If mDryRun Then
        ' in modul Test (de ex. doar blocul V.21) numerele sunt reale, dar nu sunt create de
        ' aceasta rulare: nu le trec in Rezultate, altfel fisierul ar parea deja procesat
        Jurnal.Scrie pas, "Test (DryRun): " & n & " x " & tip & " citite, dar nu le scriu in Rezultate"
    Else
        parti = Split(lista, vbCrLf)
        For r = LBound(parti) To UBound(parti)
            ScrieRezultat tip, parti(r)
        Next r
    End If

    Jurnal.Scrie pas, "export citit: " & n & " x " & tip & " (" & Replace(lista, vbCrLf, ", ") & ")  |  " & _
                      cum & " dupa " & Format$(durata, "0.0") & " s"
    t = Cronometru()
    SapNavigare.ActiveazaSap
    Jurnal.NotaLenta "aducerea SAP in fata dupa export", Cronometru() - t
End Sub

' "comanda -> factura, ..." pentru Log.
Private Function PerechiComandaFactura(ByVal comenzi As String, ByVal facturi As String) As String
    Dim c() As String, f() As String
    Dim i As Long, s As String

    c = Split(comenzi, vbCrLf)
    f = Split(facturi, vbCrLf)
    For i = 0 To UBound(c)
        If i <= UBound(f) Then s = s & IIf(Len(s) > 0, ", ", "") & c(i) & " -> " & f(i)
    Next i
    PerechiComandaFactura = s
End Function

' Exista o fereastra Excel (alt proces decat acesta) cu exportul deschis?
Private Function DeschisInAltExcel(ByVal nume As String) As Boolean
    Dim h As LongPtr
    Dim pid As Long, noi As Long
    Dim clasa As String

    clasa = "XLMAIN"
    noi = GetCurrentProcessId()
    Do
        h = FindWindowExW(0, h, StrPtr(clasa), 0)
        If h = 0 Then Exit Do
        If InStr(1, TitluFereastra(h), nume, vbTextCompare) > 0 Then
            GetWindowThreadProcessId h, pid
            If pid <> noi Then
                DeschisInAltExcel = True
                Exit Function
            End If
        End If
    Loop
End Function

Private Function CautaRegistru(ByVal nume As String) As Workbook
    Dim wb As Workbook

    For Each wb In Application.Workbooks
        If StrComp(Left$(wb.Name, Len(nume)), nume, vbTextCompare) = 0 Then
            Set CautaRegistru = wb
            Exit Function
        End If
    Next wb
End Function

' ---------------------------------------------------------------------
'  Inlocuieste {...} din Valoare.
' ---------------------------------------------------------------------
Private Function Rezolva(ByVal s As String) As String
    Dim nume As String
    Dim P As Long

    nume = Mid$(mCale, InStrRev(mCale, "\") + 1)
    P = InStrRev(nume, ".")
    If P > 1 Then nume = Left$(nume, P - 1)
    If (InStr(s, "{CALE_FISIER}") > 0 Or InStr(s, "{NUME_FISIER}") > 0 Or InStr(s, "{DOSAR_EXPORT}") > 0) And Len(mCale) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasul foloseste fisierul de intrare ({CALE_FISIER} / {NUME_FISIER} / {DOSAR_EXPORT}), " & _
                  "dar nu e inca niciunul (in Process tickets mode il aduce pasul ASTEAPTA_FISIER)."
    End If

    If InStr(s, "{COMENZI}") > 0 And Len(mComenzi) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasul foloseste {COMENZI}, dar nu am citit inca nicio comanda."
    End If
    If InStr(s, "{FACTURI}") > 0 And Len(mFacturi) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasul foloseste {FACTURI}, dar nu am citit inca nicio factura."
    End If
    If InStr(s, "{FACTURA}") > 0 And Len(mFacturi) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasul foloseste {FACTURA}, dar nu am citit inca nicio factura."
    End If
    If InStr(s, "{TICHET}") > 0 And Len(mTichet) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Pasul foloseste {TICHET}, dar nu am citit inca numarul tichetului (CITESTE TICHET)."
    End If
    s = Replace(s, "{TICHET}", mTichet)

    s = Replace(s, "{CALE_FISIER}", mCale)
    s = Replace(s, "{NUME_FISIER}", nume)
    If InStr(s, "{DOSAR_EXPORT}") > 0 Then s = Replace(s, "{DOSAR_EXPORT}", DosarExport())
    s = Replace(s, "{AZI}", Format$(Date, "dd\.mm\.yyyy"))
    s = Replace(s, "{STAMP}", mStamp)
    s = Replace(s, "{COMENZI}", mComenzi)
    s = Replace(s, "{FACTURI}", mFacturi)
    If InStr(s, "{FACTURA}") > 0 Then s = Replace(s, "{FACTURA}", UltimaFactura())   ' v3.85: factura formularului curent
    s = Replace(s, "{LUNA}", Format$(Month(Date), "00"))
    If InStr(s, "{COD_TVA}") > 0 Then s = Replace(s, "{COD_TVA}", CodTvaRulare())
    s = TokeniIntercompany(s)
    If InStr(s, "{F:") > 0 Then s = Sabloane.InlocuiesteCampuri(s)
    ' dupa {F:}: un text din formular care contine "{F:" nu se mai inlocuieste; CRLF = randuri in editorul SAP
    If InStr(s, "{TEXT_SPARES}") > 0 Then s = Replace(s, "{TEXT_SPARES}", Replace(Sabloane.TextSparesFormular(), vbCr, vbCrLf))
    Rezolva = s
End Function

' EP1 Spares (v3.48): codul de TVA al rularii, din VAT / Net. Necunoscut -> oprire (inainte de SAP,
' din VerificaFormular); 0% (intercompany) -> intreaba A4 / A0, o singura data pe rulare.
Private Function CodTvaRulare() As String
    Dim cod As String

    If Len(mCodTva) > 0 Then
        CodTvaRulare = mCodTva
        Exit Function
    End If
    cod = Sabloane.CodTvaFormular()
    If Len(cod) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Cod de TVA necunoscut: VAT / Net din formular nu dau 20% (O3), 23% (S1) sau 0%." & vbCrLf & _
                  "Fa factura de mana (de ex. cazul exceptional Z9)."
    End If
    If cod = "0" Then
        If mModLista Then
            Err.Raise ERR_CONFIG, "Flux", "TVA 0% (intercompany): cere alegerea manuala a codului de TVA (A4 sau A0)."
        End If
        AduExcelInFata                          ' in Tichete Edge e deasupra: intrebarea s-ar ascunde in spatele lui
        cod = UCase$(Trim$(InputBox("TVA 0% (document intercompany): ce cod de TVA pun in SAP?" & vbCrLf & vbCrLf & _
                                    "Scrie A4 sau A0.", "Robot SAP - cod de TVA", "A4")))
        If cod <> "A4" And cod <> "A0" Then
            Err.Raise ERR_CONFIG, "Flux", "Nu ai ales codul de TVA (A4 sau A0): rularea se opreste inainte de SAP."
        End If
    End If
    mCodTva = cod
    CodTvaRulare = cod
End Function

' EP1 Chargeable (v3.57) / JackR_EP1 (v3.73): cand Text/Description (Chargeable) sau Contact Name/Reference No
' (JackR_EP1) nu are un PO clar, il cere utilizatorului inainte de SAP.
Private Sub CerePoChargeable()
    Dim desc As String, po As String, camp As String, sablon As String

    sablon = Sabloane.SablonCurent()
    If Sabloane.EsteIntercompany() Then
        ' v3.85: PO-ul vine din randul formularului din Description-ul tichetului (acelasi text ca in C3)
        camp = "Description-ul tichetului (randul cu textul din C3)"
        desc = Sabloane.TextCampFormular("SLA Reference")
    ElseIf Sabloane.EsteJackR() Then
        camp = "Contact Name/Reference No"
        desc = Sabloane.TextCampFormular("Contact Name at Company")
    Else
        camp = "Text/Description"
        desc = Sabloane.TextCampFormular("Text Description")
    End If
    If mModLista Then
        Err.Raise ERR_CONFIG, "Flux", sablon & ": nu am gasit automat numarul PO in " & camp & "."
    End If
    AduExcelInFata
    po = Trim$(InputBox("Nu am gasit automat numarul PO in " & camp & ":" & vbCrLf & vbCrLf & _
                        Left$(desc, 250) & vbCrLf & vbCrLf & _
                        "Scrie numarul PO (fara prefix, il adauga robotul in SAP):", _
                        "Robot SAP - PO " & sablon, ""))
    po = Ep1Logica.FaraPrefixPo(po)
    If Len(po) = 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Nu ai introdus numarul PO pentru formularul " & sablon & ": rularea se opreste inainte de SAP."
    End If
    Sabloane.SeteazaPoChargeable po
    Jurnal.Scrie "Formular", sablon & ": PO introdus de utilizator: " & po
End Sub

' EP1 JackR_EP1 (v3.73): formularul nu poate merge in SAP (doar foaia Credit = credit note F-27, ambele foi,
' moneda necunoscuta, Net + VAT <> Gross): oprire inainte de SAP (in lista de tichete: tichetul se sare).
Private Sub VerificaJackR()
    Dim problema As String

    problema = Sabloane.ProblemaJackR()
    If Len(problema) > 0 Then Err.Raise ERR_CONFIG, "Flux", problema
End Sub

' ---------------------------------------------------------------------
'  v4.05: FACTURA_MAIL amanat (Config FacturaMailInFundal, liste de tichete)
'  Cat vine mailul VPSX cu factura (pana la MailFacturaMin), robotul face
'  tichetul urmator. Pasii ramasi ai tichetului amanat (factura din mail,
'  binder, atasare, inchidere, share) nu ating SAP; se fac cand vine
'  mailul: intre tichete (o cautare) sau la sfarsitul listei (asteptare
'  pana la limita fiecaruia). La o oprire, tichetele amanate primesc
'  DE VERIFICAT: factura e in SAP, tichetul nu e inchis.
' ---------------------------------------------------------------------
' True = amanat (lista trece la tichetul urmator); facut = mailul era deja in Inbox: pasul e facut.
Private Function AmanaFacturaMail(ByRef v As Variant, ByVal r As Long, ByVal sarite As String, ByVal valoare As String, _
                                  ByVal pas As String, ByRef facut As Boolean) As Boolean
    Dim motiv As String
    Dim e As Variant

    facut = False
    If Not mModLista Or mDryRun Or mSentry Or Len(mUrmatorulDinLista) = 0 Then Exit Function
    If Not Setari.CfgBoolOptional("FacturaMailInFundal", False) Then Exit Function
    motiv = MotivFaraAmanare(v, r, sarite)
    If Len(motiv) > 0 Then
        Jurnal.Scrie pas, "FACTURA_MAIL: astept mailul aici, fara amanare (" & motiv & ")"
        Exit Function
    End If
    mMailOdata = True
    mMailLimita = 0
    ExecutaPas "-", "", "FACTURA_MAIL", valoare, -1, pas
    If Not mMailLipsa Then
        facut = True
        Exit Function
    End If
    PuneAmanat v, r, sarite
    e = mAmanate(mAmanate.Count)
    Jurnal.Scrie pas, "FACTURA_MAIL: mailul cu factura nu e inca in Inbox: tichetul " & _
                      Ep1Logica.TextAmanat(mTichet, PrimaFactura(mFacturi), CDate(e(A_LIMITA))) & _
                      " asteapta. Trec la tichetul urmator si il termin cand vine mailul."
    AmanaFacturaMail = True
End Function

' De ce tichetul curent nu se poate amana la FACTURA_MAIL ("" = se poate).
Private Function MotivFaraAmanare(ByRef v As Variant, ByVal r As Long, ByVal sarite As String) As String
    Dim rr As Long
    Dim act As String

    If StrComp(mSistem, Binder.SISTEM_SPARES, vbTextCompare) <> 0 Then
        MotivFaraAmanare = "sistemul " & mSistem & ", nu EP1"
    ElseIf Len(mTichet) = 0 Or Len(mTichetSysId) = 0 Then
        MotivFaraAmanare = "fara tichet deschis in rulare"
    ElseIf mIcNr > 1 Or Sabloane.EsteIntercompany() Then
        MotivFaraAmanare = "Intercompany: formularele tichetului se inchid impreuna"
    ElseIf Len(PrimaFactura(mFacturi)) = 0 Then
        MotivFaraAmanare = "nu am citit factura"
    Else
        For rr = r + 1 To UBound(v, 1)
            If DeRulat(v, rr, sarite) Then
                act = UCase$(Trim$(CStr(v(rr, P_ACT))))
                If Not Ep1Logica.PasDupaMailAmanabil(act) Then
                    MotivFaraAmanare = "dupa el urmeaza pasul " & CStr(v(rr, P_NR)) & " (" & act & ")"
                    Exit Function
                End If
            End If
        Next rr
    End If
End Function

' Tichetul curent intra in mAmanate, cu pasii lui de la FACTURA_MAIL (randul r) pana la sfarsit.
Private Sub PuneAmanat(ByRef v As Variant, ByVal r As Long, ByVal sarite As String)
    Dim pasi() As Variant
    Dim rr As Long, n As Long

    For rr = r To UBound(v, 1)
        If DeRulat(v, rr, sarite) Then
            ReDim Preserve pasi(0 To n)
            pasi(n) = Array(CStr(v(rr, P_NR)), UCase$(Trim$(CStr(v(rr, P_FER)))), Trim$(CStr(v(rr, P_TITLU))), _
                            UCase$(Trim$(CStr(v(rr, P_ACT)))), CStr(v(rr, P_VAL)))
            n = n + 1
        End If
    Next rr
    If mAmanate Is Nothing Then Set mAmanate = New Collection
    mAmanate.Add Array(mTichet, mTichetSysId, mTichetTitlu, mCale, mSistem, mFacturi, mComenzi, _
                       Now + TimeSerial(0, Ep1Logica.MinuteMailFactura(Setari.CfgOptional("MailFacturaMin", "10")), 0), _
                       pasi, Sabloane.SablonCurent(), mFormularTichet)
End Sub

' Tichetele amanate: cele al caror mail a venit se termina acum (o cautare pe tichet); laSfarsit = lista s-a terminat,
' fiecare asteapta mailul pana la limita lui. Un tichet terminat se numara rezolvat, unul cu eroare cu probleme. La OPRESTE,
' cele ramase primesc DE VERIFICAT si oprirea merge mai departe (lista se opreste).
Private Sub TerminaAmanate(ByVal laSfarsit As Boolean, ByRef reusite As Long, ByRef nProb As Long, ByRef prob As String)
    Dim e As Variant
    Dim i As Long
    Dim rez As String, motiv As String, rest As String

    If mAmanate Is Nothing Then Exit Sub
    If laSfarsit Then Jurnal.Scrie "Flux", "LISTA TICHETE: termin tichetele care asteapta mailul facturii: " & ListaAmanate()
    i = 1
    Do While i <= mAmanate.Count
        e = mAmanate(i)
        rez = TerminaAmanat(e, laSfarsit)
        If rez = "ASTEAPTA" Then
            i = i + 1
        Else
            mAmanate.Remove i
            If rez = "OK" Then
                reusite = reusite + 1
            Else
                motiv = Mid$(rez, InStr(rez & vbTab, vbTab) + 1)
                nProb = nProb + 1
                prob = prob & IIf(Len(prob) > 0, vbCrLf, "") & "  - " & CStr(e(A_TICHET)) & ": " & BrowserLogica.MotivScurtTichet(motiv)
                If Left$(rez, 6) = "OPRIT" & vbTab Then
                    rest = InchideAmanateLaOprire(nProb, prob)
                    mTichet = ""                            ' oprirea e intre tichete: tichetul listei e terminat
                    Err.Raise ERR_OPRIRE, "Flux", motiv & IIf(Len(rest) > 0, " " & rest, "")
                End If
            End If
        End If
    Loop
    If mAmanate.Count = 0 Then Set mAmanate = Nothing
    Foi.ActualizeazaRezumatSigur
End Sub

' Un tichet amanat: starea lui inapoi si pasii lui de la FACTURA_MAIL. laSfarsit = asteapta mailul pana la limita lui;
' altfel o singura cautare. -> "OK", "ASTEAPTA" (mailul nu e inca), "PROBLEMA<TAB>motiv" sau "OPRIT<TAB>motiv" (OPRESTE).
Private Function TerminaAmanat(ByVal e As Variant, ByVal laSfarsit As Boolean) As String
    Dim pasi As Variant, p As Variant
    Dim i As Long, nrErr As Long
    Dim pas As String, descr As String

    pas = "Tichet amanat " & CStr(e(A_TICHET))
    On Error GoTo Esec
    RestaureazaAmanat e
    pasi = e(A_PASI)
    For i = LBound(pasi) To UBound(pasi)
        p = pasi(i)
        pas = "Pas " & CStr(p(0)) & " (" & mTichet & ", amanat)"
        mRezPas = ""
        If CStr(p(3)) = "FACTURA_MAIL" Then
            mMailOdata = Not laSfarsit
            mMailLimita = CDate(e(A_LIMITA))
            Interfata.Stare "Tichetul " & mTichet & " (amanat): " & IIf(laSfarsit, "astept", "caut") & " mailul cu factura " & _
                            PrimaFactura(mFacturi) & IIf(laSfarsit, " (cel mult pana la " & Format$(mMailLimita, "hh:nn") & ")", "") & "..."
            ExecutaPas CStr(p(1)), CStr(p(2)), "FACTURA_MAIL", CStr(p(4)), -1, pas
            If mMailLipsa Then
                TerminaAmanat = "ASTEAPTA"
                Exit Function
            End If
            Jurnal.Scrie pas, "a venit mailul facturii: termin tichetul amanat " & mTichet
        Else
            ExecutaPas CStr(p(1)), CStr(p(2)), CStr(p(3)), CStr(p(4)), -1, pas
        End If
        Tastatura.VerificaOprire
    Next i
    Jurnal.Scrie "Flux", "SFARSIT (tichet amanat " & mTichet & "): factura din mail, binder si inchidere facute"
    TerminaAmanat = "OK"
    Exit Function
Esec:
    nrErr = Err.Number
    descr = Err.Description
    Resume Problema
Problema:
    On Error Resume Next                          ' fara bucla: o eroare de aici nu se mai intoarce in Esec
    mMailOdata = False
    mMailLimita = 0
    If mTichetInchis Then
        ' ca la v3.79: tichetul e inchis cu factura; eroarea e dupa inchidere (de ex. copia pe share)
        Jurnal.Scrie pas, "tichetul amanat " & mTichet & " e deja inchis (Resolved); eroare dupa inchidere: " & descr
        TerminaAmanat = "OK"
        Exit Function
    End If
    Jurnal.Scrie pas, "TICHET AMANAT " & mTichet & " - PROBLEMA: " & descr
    ScrieRezultat "DE VERIFICAT", pas & ": " & descr
    TerminaAmanat = IIf(EsteOprireUtilizator(nrErr, descr), "OPRIT", "PROBLEMA") & vbTab & descr
End Function

' Starea tichetului amanat inapoi in rulare: tichetul, formularul (recunoscut din nou, acelasi sablon), facturile, sistemul.
Private Sub RestaureazaAmanat(ByVal e As Variant)
    mTichet = CStr(e(A_TICHET))
    mTichetSysId = CStr(e(A_SYSID))
    mTichetTitlu = CStr(e(A_TITLU))
    mCale = CStr(e(A_CALE))
    mFormularTichet = CStr(e(A_FORMULAR))
    mSistem = CStr(e(A_SISTEM))
    mFacturi = CStr(e(A_FACTURI))
    mComenzi = CStr(e(A_COMENZI))
    mTichetInchis = False
    ReseteazaIntercompany
    Setari.CfgSet "SistemActiv", mSistem
    Setari.InvalideazaCache
    If Sabloane.Recunoaste(mCale, True) = SablonLogica.REC_NU Or _
       StrComp(Sabloane.SablonCurent(), CStr(e(A_SABLON)), vbTextCompare) <> 0 Then
        Err.Raise ERR_CONFIG, "Flux", "Tichetul amanat " & mTichet & ": formularul " & mCale & " nu mai e recunoscut ca " & _
                  CStr(e(A_SABLON)) & ". Factura " & PrimaFactura(mFacturi) & " e creata in SAP: termina tichetul de mana."
    End If
End Sub

' La oprirea listei: tichetele amanate raman neterminate (factura e in SAP, tichetul nu e inchis). Fiecare primeste
' DE VERIFICAT in Rezultate si intra in raport. Intoarce textul pentru mesajul de oprire ("" = niciunul).
Private Function InchideAmanateLaOprire(ByRef nProb As Long, ByRef prob As String) As String
    Dim e As Variant
    Dim i As Long
    Dim t As String, factura As String, salvTichet As String, salvCale As String, salvSistem As String

    If mAmanate Is Nothing Then Exit Function
    salvTichet = mTichet
    salvCale = mCale
    salvSistem = mSistem
    On Error Resume Next
    For i = 1 To mAmanate.Count
        e = mAmanate(i)
        factura = PrimaFactura(CStr(e(A_FACTURI)))
        mTichet = CStr(e(A_TICHET))
        mCale = CStr(e(A_CALE))
        mSistem = CStr(e(A_SISTEM))
        ScrieRezultat "DE VERIFICAT", "FACTURA_MAIL amanat: factura " & factura & " e creata in SAP, dar tichetul nu e inchis " & _
                                      "(lista oprita inainte de mailul facturii)"
        Jurnal.Scrie "Flux", "TICHET AMANAT NETERMINAT " & Ep1Logica.TextAmanat(mTichet, factura, CDate(e(A_LIMITA))) & _
                             ": factura e in SAP, tichetul NU e inchis"
        nProb = nProb + 1
        prob = prob & IIf(Len(prob) > 0, vbCrLf, "") & "  - " & mTichet & ": factura " & factura & _
               " creata, asteapta mailul; tichetul NU e inchis"
        t = t & IIf(Len(t) > 0, ", ", "") & Ep1Logica.TextAmanat(mTichet, factura, CDate(e(A_LIMITA)))
    Next i
    mTichet = salvTichet
    mCale = salvCale
    mSistem = salvSistem
    Set mAmanate = Nothing
    On Error GoTo 0
    InchideAmanateLaOprire = "ATENTIE: tichete cu factura creata in SAP care asteptau mailul facturii (NU sunt inchise; " & _
                             "termina-le de mana: factura din mail, binder, inchidere): " & t & "."
End Function

' "AFC1 (factura ..., pana la hh:nn), AFC2 (...)" pentru Log.
Private Function ListaAmanate() As String
    Dim i As Long
    Dim e As Variant

    If mAmanate Is Nothing Then Exit Function
    For i = 1 To mAmanate.Count
        e = mAmanate(i)
        ListaAmanate = ListaAmanate & IIf(i > 1, ", ", "") & _
                       Ep1Logica.TextAmanat(CStr(e(A_TICHET)), PrimaFactura(CStr(e(A_FACTURI))), CDate(e(A_LIMITA)))
    Next i
End Function

' Lista tichete: pauza dintre tichete (Config PauzaIntreTicheteSec, din v4.01; 0 = fara), cu numaratoare pe Panou si verificare OPRESTE.
Private Sub AsteaptaIntreTichete(ByVal secunde As Long, ByVal urmatorul As String, ByVal idx As Long, ByVal total As Long)
    Dim t0 As Double, ramas As Double
    Dim n As Long, afisat As Long

    t0 = Cronometru()
    afisat = -1
    Do
        Tastatura.VerificaOprire
        ramas = secunde - (Cronometru() - t0)
        If ramas <= 0 Then Exit Do
        n = -Int(-ramas)
        If n <> afisat Then
            afisat = n
            Interfata.Stare "Lista tichete (" & idx & "/" & total & "): urmatorul tichet " & urmatorul & " in " & n & " s..."
        End If
        PompaMesaje
        Sleep 100
    Loop
End Sub

' v4.02: eticheta capturii din cutia neagra: pasul, actiunea, valoarea (scurt) si rezultatul.
Private Function EtichetaCutie(ByVal rezultat As String) As String
    EtichetaCutie = "pas" & mPasCurent & " " & mActCurent & " " & Left$(Trim$(mValCurent), 40) & " = " & rezultat
End Function

' v4.02: foaia de pasi a rularii, pentru cutia neagra ("" = necunoscuta). Fara erori: e chemata si la oprire.
Private Function FoaiePasiCutie() As String
    On Error Resume Next
    FoaiePasiCutie = Setari.NumeFoaiePasi(mSistem)
    On Error GoTo 0
End Function

' v4.01: Config PauzaIntreTicheteSec (pana la v4.00 erau 5 s fixe): 0..60 s, implicit 1.
Private Function PauzaIntreTichete() As Long
    PauzaIntreTichete = RitmLogica.PauzaIntreTichete(Setari.CfgOptional("PauzaIntreTicheteSec", CStr(RitmLogica.PAUZA_TICHETE_IMPLICITA)))
End Function

Private Sub AfiseazaRaportLista(ByVal total As Long, ByVal reusite As Long, ByVal cuProbleme As Long, ByVal probleme As String, _
                                ByVal aprobari As String)
    Dim text As String, cale As String

    text = RezultateLogica.TextRaportLista(total, reusite, cuProbleme, probleme, aprobari)
    cale = PastreazaRaport(text)
    MsgBox RezultateLogica.TextScurtPentruMesaj(text, cale), _
           IIf(cuProbleme > 0 Or Len(aprobari) > 0, vbExclamation, vbInformation) + vbSystemModal, "Robot SAP - Lista tichete"
End Sub

' v3.77: un singur tichet, comanda facuta, dar clientul cere aprobare (Approval Framework): mesajul de la sfarsit.
Private Sub AfiseazaAprobare(ByVal aprobari As String)
    Dim text As String

    text = RezultateLogica.TextAprobareSingur(aprobari)
    MsgBox RezultateLogica.TextScurtPentruMesaj(text, PastreazaRaport(text)), vbExclamation + vbSystemModal, "Robot SAP - Aprobare"
End Sub

' v3.79 (N7): raportul de la sfarsit nu se mai pierde dupa OK: intra in Log, intr-un fisier din Downloads
' (RobotSAP-raport-<data>.txt) si se redeschide din Panou > ... > Raportul ultimei liste. Intoarce calea ("" = nescris).
Private Function PastreazaRaport(ByVal text As String) As String
    Dim cale As String

    On Error GoTo Gata
    Jurnal.Scrie "Flux", "RAPORT: " & Replace(Replace(text, vbCrLf, " | "), vbLf, " | ")
    cale = Fisier.DosarDownloads() & "\RobotSAP-raport-" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    Capturi.ScrieText cale, text
    If Len(Dir$(cale)) = 0 Then cale = ""
    Pupitru.Seteaza Pupitru.PD_RAPORT_LISTA, cale
    PastreazaRaport = cale
Gata:
End Function

' ---------------------------------------------------------------------
'  v3.77: tichetele care nu sunt Open (de ex. Awaiting Info) se proceseaza
'  doar daca utilizatorul confirma, pe fiecare tichet (si intr-o lista).
'  Nu = tichetul se sare: in lista, robotul trece la urmatorul tichet.
' ---------------------------------------------------------------------
Private Sub ConfirmaStareTichet(ByVal numar As String, ByVal pas As String)
    Dim stare As String
    Dim raspuns As Long

    stare = IIf(Len(mTichetStare) > 0, mTichetStare, "(necunoscuta)")
    ' v3.81 (SENTRY MODE): nimeni nu raspunde la intrebare. Tichetul luat de Sentry cu Assign to me poate fi New; orice alta
    ' stare care nu e Open se sare direct.
    If mSentry Then
        If Len(mSentryAcceptNou) > 0 And UCase$(numar) = mSentryAcceptNou And _
           Tichete.UltimaStareCod() = BrowserLogica.STARE_NEW Then
            Jurnal.Scrie pas, "SENTRY: tichetul " & numar & " e New dupa Assign to me: il procesez"
            Exit Sub
        End If
        Jurnal.Scrie pas, "SENTRY: tichetul " & numar & " are starea " & stare & " (nu Open): il sar, fara intrebare"
        Err.Raise ERR_OPRIRE, "Flux", "Tichetul " & numar & " are starea " & stare & ": " & SARIT_NECONFIRMAT & "."
    End If
    Jurnal.Scrie pas, "tichetul " & numar & " are starea " & stare & " (nu Open): cer confirmarea ta"
    AduExcelInFata
    ' v3.79 (N5): 60 s fara niciun clic = Nu, ca o lista nesupravegheata sa nu stea pe loc
    raspuns = Tichete.IntrebareCuTimp(BrowserLogica.IntrebareStareTichet(numar, stare, mTichetTitlu, IIf(mModLista, mUrmatorulDinLista, "")), _
                                      "Robot SAP - tichet " & numar, BrowserLogica.SECUNDE_INTREBARE_STARE)
    If BrowserLogica.ProceseazaDupaRaspunsStare(raspuns) Then
        Jurnal.Scrie pas, "confirmat de tine: procesez tichetul " & numar & " (stare " & stare & ")"
        Exit Sub
    End If
    If raspuns = BrowserLogica.RASPUNS_TIMEOUT Then Jurnal.Scrie pas, "niciun raspuns in " & BrowserLogica.SECUNDE_INTREBARE_STARE & " s: sar tichetul"
    Jurnal.Scrie pas, "tichetul " & numar & " (stare " & stare & ") " & SARIT_NECONFIRMAT
    Err.Raise ERR_OPRIRE, "Flux", "Tichetul " & numar & " are starea " & stare & ": " & SARIT_NECONFIRMAT & "."
End Sub

' ---------------------------------------------------------------------
'  v3.78: aprobarea ServiceNow (Initiate Approval). Doar tichetele EP1 cu
'  un Internal User din Config (AprobareInternalUser, coloana EP1; v3.83:
'  mai multe nume despartite prin ";", BrowserLogica.InternalUserPotrivit). Fara
'  "approved" robotul nu intra in SAP: netrimis -> Initiate Approval si
'  tichetul se sare; in asteptare -> se sare; respins / neclar -> oprire.
'  True = tichetul se opreste aici (mMesajAprobareSN), fara binder si SAP.
' ---------------------------------------------------------------------
Private Function AprobareServiceNow(ByVal sistem As String, ByVal pas As String) As Boolean
    Dim user As String, stare As String, detalii As String, client As String
    Dim approver As String, comentariu As String, rez As String
    Dim confirma As Boolean

    If StrComp(sistem, Binder.SISTEM_SPARES, vbTextCompare) <> 0 Or Len(mTichetSysId) = 0 Then Exit Function
    user = Setari.CfgPentruProfil("AprobareInternalUser", Binder.SISTEM_SPARES, "")
    If Not BrowserLogica.InternalUserPotrivit(mTichetInternalUser, user) Then
        If Len(Trim$(user)) > 0 And Sabloane.EsteJackR() Then
            Jurnal.Scrie pas, "aprobare ServiceNow: formular JackR_EP1, dar Internal User e '" & mTichetInternalUser & _
                              "', care nu e in AprobareInternalUser (" & user & "): fara Initiate Approval, merg mai departe"
        End If
        Exit Function
    End If
    stare = Tichete.StareAprobare(mTichetSysId, detalii)
    Jurnal.Scrie pas, "aprobare ServiceNow (Internal User " & mTichetInternalUser & "): " & stare & " | " & detalii
    If stare = BrowserLogica.APROBARE_APROBAT Then Exit Function
    If stare = BrowserLogica.APROBARE_ASTEPTARE Then
        SariPentruAprobare "in asteptarea aprobarii (" & detalii & "); nu retrimit si nu intru in SAP", pas
    ElseIf stare = BrowserLogica.APROBARE_NETRIMIS Then
        client = Trim$(Sabloane.TextCampFormular("Customer Number"))
        If Len(client) = 0 Then
            Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & " trebuie trimis la aprobare, dar formularul nu are Customer " & _
                      "Number (pentru comentariu). Fa-l de mana; nu a intrat in SAP."
        End If
        approver = Trim$(Setari.CfgPentruProfil("AprobareApprover", Binder.SISTEM_SPARES, ""))
        comentariu = BrowserLogica.TextComentariuAprobare(Setari.CfgPentruProfil("AprobareComentariu", Binder.SISTEM_SPARES, ""), client)
        If Not BrowserLogica.ApproverSigur(approver) Or Len(comentariu) = 0 Then
            Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & " trebuie trimis la aprobare, dar in Config (coloana EP1) lipsesc " & _
                      "AprobareApprover (user ID) sau AprobareComentariu. Completeaza-le; tichetul nu a intrat in SAP."
        End If
        confirma = (UCase$(Trim$(Setari.CfgPentruProfil("ConfirmaAprobare", Binder.SISTEM_SPARES, "DA"))) <> "NU")
        Interfata.Stare "Tichet " & mTichet & ": Initiate Approval (" & approver & ")..."
        rez = Tichete.InitiazaAprobare(mTichet, mTichetSysId, approver, comentariu, mDryRun, confirma)
        If rez = "TEST" Then
            SariPentruAprobare "Test: fereastra Initiate Approval completata (" & approver & ", toate fisierele) si inchisa cu X, " & _
                               "fara Request Approval", pas
        ElseIf rez = "DEJA" Then
            SariPentruAprobare "pagina tichetului arata deja o aprobare; nu retrimit si nu intru in SAP", pas
        Else
            SariPentruAprobare "trimis la aprobare (" & approver & IIf(rez = "MANUAL", ", completat de tine", "") & _
                               "); reia tichetul dupa aprobare. Nu a intrat in SAP", pas
            VerificaTrimiterea pas
        End If
    ElseIf stare = BrowserLogica.APROBARE_RESPINS Then
        Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & ": aprobarea ServiceNow a fost respinsa (" & detalii & "). " & _
                  "Fa-l de mana; nu a intrat in SAP."
    Else
        Err.Raise ERR_CONFIG, "Flux", "Tichetul " & mTichet & ": nu pot stabili sigur aprobarea ServiceNow (" & detalii & "). " & _
                  "Verifica aprobarea de mana; fara aprobare nu intru in SAP."
    End If
    AprobareServiceNow = True
End Function

' Un tichet care nu e Open si asteapta aprobarea ServiceNow se sare fara intrebare, inainte de formular.
' O aprobare care nu se poate citi nu opreste nimic: urmeaza intrebarea pentru tichetele care nu sunt Open.
Private Function AprobareInAsteptare(ByVal numar As String, ByVal pas As String) As Boolean
    Dim stare As String, detalii As String

    On Error Resume Next
    stare = Tichete.StareAprobare(mTichetSysId, detalii)
    If Err.Number <> 0 Then
        Jurnal.Scrie pas, "aprobarea tichetului " & numar & " nu s-a putut citi (" & Err.Description & ")"
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    If stare <> BrowserLogica.APROBARE_ASTEPTARE Then Exit Function
    SariPentruAprobare "stare " & mTichetStare & ", in asteptarea aprobarii (" & detalii & "); nu intru in SAP", pas
    AprobareInAsteptare = True
End Function

' Tichetul se opreste inainte de SAP din cauza aprobarii: mesajul de la sfarsit, randul raportului listei
' (RezultateLogica.LinieAprobareSN) si, in Real, randul SARIT din Rezultate.
Private Sub SariPentruAprobare(ByVal text As String, ByVal pas As String)
    mMesajAprobareSN = "Tichetul " & mTichet & ": " & text & "."
    mAprobare = RezultateLogica.LinieAprobareSN(mTichet, text)
    Jurnal.Scrie pas, "APROBARE SERVICENOW " & mTichet & ": " & text
    If Not mDryRun Then ScrieRezultat "SARIT", "Aprobare ServiceNow: " & text, mTichet
End Sub

' Dupa Request Approval: ServiceNow arata cererea (approval requested sau randuri de aprobare)? Doar in Log.
Private Sub VerificaTrimiterea(ByVal pas As String)
    Dim i As Long, stare As String, detalii As String

    For i = 1 To 6
        PauzaFixa 3000
        On Error Resume Next
        stare = Tichete.StareAprobare(mTichetSysId, detalii)
        If Err.Number <> 0 Then detalii = Err.Description
        Err.Clear
        On Error GoTo 0
        If stare = BrowserLogica.APROBARE_ASTEPTARE Or stare = BrowserLogica.APROBARE_APROBAT Then
            Jurnal.Scrie pas, "aprobare ServiceNow dupa trimitere: " & stare & " | " & detalii
            Exit Sub
        End If
    Next i
    Jurnal.Scrie pas, "aprobare ServiceNow dupa trimitere: ServiceNow nu arata inca cererea (" & stare & " | " & detalii & _
                      "). Verifica tichetul."
End Sub

' ---------------------------------------------------------------------
'  v3.77: la oprirea unui tichet (si la o problema care sare tichetul din
'  lista), tot ce trebuie pentru depanare: in Log liniile DIAGNOSTIC, in
'  Rezultate randul OPRIT (in Test doar Log-ul). Un tichet sarit pentru
'  ca nu ai confirmat starea lui primeste doar randul SARIT.
' ---------------------------------------------------------------------
Private Sub ScrieDiagnosticOprire(ByVal pas As String, ByVal descr As String, ByVal nrErr As Long, ByVal srcErr As String, _
                                  ByVal documentCreat As Boolean, ByVal pozitieLista As String, ByVal tichet As String, _
                                  Optional ByVal doarLog As Boolean = False)
    Dim create As String, fata As String, stare As String

    On Error Resume Next
    stare = IIf(Len(mTichetStare) > 0, mTichetStare, "-")
    If InStr(1, descr, SARIT_NECONFIRMAT, vbTextCompare) > 0 Then
        If Not mDryRun Then ScrieRezultat "SARIT", "Stare " & stare & ": nu ai confirmat procesarea (nu a intrat in SAP)", tichet
        Exit Sub
    End If
    If InStr(1, descr, BrowserLogica.MESAJ_REDESCHIS, vbTextCompare) > 0 Then      ' v3.78
        If Not mDryRun Then ScrieRezultat "SARIT", BrowserLogica.MESAJ_REDESCHIS, tichet
        Exit Sub
    End If
    If InStr(1, descr, BrowserLogica.MARCAJ_NUMERE_PE_TICHET, vbTextCompare) > 0 Then   ' v3.79
        If Not mDryRun Then ScrieRezultat "SARIT", BrowserLogica.MotivScurtTichet(descr), tichet
        Exit Sub
    End If
    If documentCreat Then create = mCreate
    fata = DescrieFereastra(GetForegroundWindow())
    Jurnal.Scrie pas, "DIAGNOSTIC tichet: " & IIf(Len(tichet) > 0, tichet, "-") & " | stare la preluare: " & stare & _
                      IIf(Len(pozitieLista) > 0, " | in lista: " & pozitieLista, "") & _
                      IIf(Len(mTichetTitlu) > 0, " | titlu: " & Left$(mTichetTitlu, 100), "") & _
                      IIf(Len(mTichetSysId) > 0, " | sys_id " & mTichetSysId, "")
    Jurnal.Scrie pas, "DIAGNOSTIC pas: " & mPasCurent & " (" & mKCurent & " din rulare) | bloc " & mBlocCurent & " | " & _
                      mActCurent & " " & Left$(Replace(mValCurent, vbCrLf, " "), 80) & " | fereastra " & mFerCurent & _
                      IIf(Len(mTitluCurent) > 0, " '" & mTitluCurent & "'", "")
    Jurnal.Scrie pas, "DIAGNOSTIC eroare: " & nrErr & " (" & srcErr & "): " & descr
    Jurnal.Scrie pas, "DIAGNOSTIC documente: create in rulare: " & _
                      IIf(Len(create) > 0, Replace(Trim$(Replace(create, ";", " ")), " ", ", "), "niciunul") & _
                      " | comenzi: " & IIf(Len(mComenzi) > 0, Replace(mComenzi, vbCrLf, ", "), "-") & _
                      " | facturi: " & IIf(Len(mFacturi) > 0, Replace(mFacturi, vbCrLf, ", "), "-") & _
                      " | client: " & IIf(Len(mClientCurent) > 0, mClientCurent, "-")
    Jurnal.Scrie pas, "DIAGNOSTIC rulare: sistem " & IIf(Len(mSistem) > 0, mSistem, "-") & " | mod " & IIf(mDryRun, "Test", "Real") & _
                      " | formular " & IIf(Len(mCale) > 0, mCale, "-") & " | in fata la oprire: " & fata
    If mDryRun Or Len(tichet) = 0 Or doarLog Then Exit Sub     ' v3.79: doarLog = tichet deja inchis, fara randul OPRIT
    ScrieRezultat "OPRIT", RezultateLogica.RezumatOprire(pas, BrowserLogica.MotivScurtTichet(descr), stare, mComenzi, mFacturi, _
                  create, mClientCurent), tichet
End Sub

' ---------------------------------------------------------------------
'  v3.77: "Continua lista" (Panou). La oprirea unui tichet dintr-o lista,
'  tichetele ramase raman in PanouDate (butonul le arata); raportul de
'  pana atunci ramane aici, ca raportul final sa le cuprinda pe toate.
' ---------------------------------------------------------------------
Private Sub PastreazaListaOprita(ByVal tichet As String, ByVal ramase As String, ByVal baza As Long, ByVal reusite As Long, _
                                 ByVal nProbleme As Long, ByVal probleme As String, ByVal aprobari As String, _
                                 ByVal linieProblema As String, ByVal dejaNumarat As Boolean)
    On Error Resume Next
    mContBaza = baza
    mContReusite = reusite
    mContNProbleme = nProbleme
    mContProbleme = probleme
    mContAprobari = aprobari
    mContProblemaTichet = linieProblema
    mContDejaNumarat = dejaNumarat
    Pupitru.Seteaza Pupitru.PD_TICHET_OPRIT, tichet
    Pupitru.Seteaza Pupitru.PD_LISTA_RAMASA, ramase
    Jurnal.Scrie "Flux", "LISTA TICHETE oprita la " & tichet & ". Raman: " & ramase & _
                         " (Panou > Continua lista: sare peste " & tichet & " si continua cu ele)"
End Sub

' O rulare noua (PORNESTE, alt tichet ales, OPRESTE dupa oprire) uita lista oprita.
Public Sub UitaListaOprita()
    On Error Resume Next
    mContCerere = False
    mContBaza = 0
    mContReusite = 0
    mContNProbleme = 0
    mContProbleme = ""
    mContAprobari = ""
    mContProblemaTichet = ""
    mContDejaNumarat = False
    Pupitru.Seteaza Pupitru.PD_TICHET_OPRIT, ""
    Pupitru.Seteaza Pupitru.PD_LISTA_RAMASA, ""
End Sub

' Butonul "Continua lista": opritInca = tichetul a ramas oprit (se sare: randul SARIT in Rezultate); altfel l-ai
' terminat cu Continua de la pasul si se numara rezolvat. Apoi Interfata porneste lista cu tichetele ramase.
Public Sub PregatesteContinuareLista(ByVal tichet As String, ByVal opritInca As Boolean)
    Dim p As Long

    If mRuleaza Then Exit Sub
    If Len(Trim$(tichet)) = 0 Then
        ' v3.79: lista oprita dupa un tichet terminat: nimic de sarit sau de numarat
        Jurnal.Scrie "Flux", "LISTA TICHETE: continui cu tichetele ramase (oprirea a fost dupa un tichet terminat)"
    ElseIf opritInca Then
        Jurnal.Scrie "Flux", "LISTA TICHETE: sar peste " & tichet & " (oprit, ramane nerezolvat) la cererea ta; continui cu urmatorul tichet"
        If Not Setari.CfgBool("DryRun") Then ScrieRezultatSigur "SARIT", "Oprit si sarit (Panou: Continua lista); ramane de facut de mana. " & _
                                                          "Detaliile: randul OPRIT si Log-ul (DIAGNOSTIC).", tichet
        If Not mContDejaNumarat Then
            mContNProbleme = mContNProbleme + 1
            If Len(mContProblemaTichet) > 0 Then mContProbleme = mContProbleme & IIf(Len(mContProbleme) > 0, vbCrLf, "") & _
                                                                 mContProblemaTichet & " (sarit de tine)"
        End If
    Else
        Jurnal.Scrie "Flux", "LISTA TICHETE: " & tichet & " terminat (Continua de la pasul); continui lista"
        mContReusite = mContReusite + 1
        If mContDejaNumarat And mContNProbleme > 0 Then
            mContNProbleme = mContNProbleme - 1
            p = InStrRev(mContProbleme, vbCrLf)
            If p > 0 Then mContProbleme = Left$(mContProbleme, p - 1) Else mContProbleme = ""
        End If
    End If
    mContDejaNumarat = False
    mContProblemaTichet = ""
    mContCerere = True
End Sub

Private Function EsteOprireUtilizator(ByVal nrErr As Long, ByVal descr As String) As Boolean
    EsteOprireUtilizator = (nrErr = ERR_OPRIRE And InStr(1, descr, "Oprit de utilizator (", vbTextCompare) > 0)
End Function

' Daca un tichet din lista a esuat dupa activarea SAP (inainte de crearea unui document), readuce SAP la Easy Access.
Private Function AsiguraEasyAccessDacaSapDeschis(ByVal sapActivat As Boolean, ByVal docCreat As Boolean) As Boolean
    Dim clase As String, popup As String
    Dim h As LongPtr, hp As LongPtr
    Dim i As Long

    If Not sapActivat Then
        AsiguraEasyAccessDacaSapDeschis = True
        Exit Function
    End If
    On Error GoTo Esec
    clase = Setari.Cfg("SapClase")
    popup = Setari.Cfg("PopupClase")
    SapNavigare.ActiveazaSapCuPopup
    If SapNavigare.AsteaptaFereastra(clase, "SAP Easy Access", 1, True, False, False, True) <> 0 Then
        AsiguraEasyAccessDacaSapDeschis = True
        Exit Function
    End If
    If docCreat Then Exit Function
    For i = 1 To 5
        hp = SapNavigare.AsteaptaFereastra(popup, "Exit Editing", 1, True, False, True, True)
        If hp <> 0 Then
            Tastatura.ApasaTaste "ENTER", hp
        ElseIf SapNavigare.AsteaptaFereastra(clase, "SAP Easy Access", 1, True, False, False, True) <> 0 Then
            AsiguraEasyAccessDacaSapDeschis = True
            Exit Function
        Else
            h = SapNavigare.AsteaptaFereastra(clase, "", 1, True, False, False, True)
            If h <> 0 Then Tastatura.ApasaTaste "F3", h
        End If
        Sleep 500
        PompaMesaje
    Next i
    AsiguraEasyAccessDacaSapDeschis = (SapNavigare.AsteaptaFereastra(clase, "SAP Easy Access", 2, True, False, False, True) <> 0)
    Exit Function
Esec:
    If EsteOprireUtilizator(Err.Number, Err.Description) Then Err.Raise Err.Number, Err.Source, Err.Description
    AsiguraEasyAccessDacaSapDeschis = False
End Function

Private Function DosarExport() As String
    Dim d As String

    d = Setari.CfgOptional("DosarExport", "")
    If Len(d) = 0 Then
        If InStrRev(mCale, "\") > 1 Then d = Left$(mCale, InStrRev(mCale, "\") - 1) Else d = Fisier.DosarDownloads()
    End If
    If Right$(d, 1) = "\" Then d = Left$(d, Len(d) - 1)
    DosarExport = d
End Function

Private Function ClaseFereastra(ByVal fer As String) As String
    If fer = "POPUP" Then
        ClaseFereastra = Setari.Cfg("PopupClase")
    ElseIf fer = "WEB" Then
        ClaseFereastra = Setari.CfgOptional("WebClase", "Chrome_WidgetWin_1")
    Else
        ClaseFereastra = Setari.Cfg("SapClase")
    End If
End Function

' Aduce in prim-plan fereastra cu clasa si titlul date.
Private Sub ActiveazaFereastra(ByVal clase As String, ByVal titlu As String)
    Dim parti() As String
    Dim i As Long
    Dim c As String
    Dim h As LongPtr, gasit As LongPtr
    Dim t0 As Double

    parti = Split(clase, "|")
    For i = LBound(parti) To UBound(parti)
        c = Trim$(parti(i))
        h = 0
        Do
            h = FindWindowExW(0, h, StrPtr(c), 0)
            If h = 0 Then Exit Do
            If IsWindowVisible(h) <> 0 Then
                If Potriveste(TitluFereastra(h), titlu, False) Then
                    gasit = h
                    Exit Do
                End If
            End If
        Loop
        If gasit <> 0 Then Exit For
    Next i

    If gasit = 0 Then
        Err.Raise ERR_FEREASTRA, "Flux", "Nu gasesc fereastra '" & titlu & "' ca sa o readuc in fata."
    End If

    SapNavigare.ForteazaPrimPlan gasit
    t0 = Cronometru()
    Do While GetForegroundWindow() <> gasit
        If Cronometru() - t0 > 5 Then
            Err.Raise ERR_FEREASTRA, "Flux", "Nu am putut readuce in fata fereastra '" & titlu & "'."
        End If
        PompaMesaje
        Sleep 50
    Loop
End Sub

Private Sub AduExcelInFata()
    On Error Resume Next
    AppActivate Application.Caption
End Sub

' ---------------------------------------------------------------------
'  Verifica pasii inainte de a atinge SAP-ul (aceeasi verificare ca
'  butonul "Valideaza pasii" din foaie).
' ---------------------------------------------------------------------
Private Sub ValideazaPasi(ByVal ws As Worksheet, ByRef v As Variant)
    Dim gresite As New Collection
    Dim probleme As String
    Dim linii() As String
    Dim i As Long, mesaj As String

    probleme = EditorPasi.ProblemePasi(v, EditorPasi.PrimulRand(ws), gresite)
    If Len(probleme) = 0 Then Exit Sub

    linii = Split(probleme, vbCrLf)
    For i = LBound(linii) To UBound(linii)
        If Len(linii(i)) > 0 And i < 5 Then mesaj = mesaj & vbCrLf & linii(i)
    Next i
    Err.Raise ERR_CONFIG, "Flux", "Foaia " & ws.Name & " are probleme:" & mesaj & vbCrLf & vbCrLf & _
              "Apasa ""Valideaza pasii"" in foaie ca sa le vezi pe toate."
End Sub

' ---------------------------------------------------------------------
'  Foaia Rezultate:  Ora | Sistem | Fisier | Tip | Numar / mesaj
' ---------------------------------------------------------------------
Private Sub ScrieRezultat(ByVal tip As String, ByVal numar As String, Optional ByVal tichet As String = "")
    Dim ws As Worksheet
    Dim r As Long
    Dim tic As String

    tic = tichet
    If Len(tic) = 0 Then tic = mTichet

    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_REZ)
    Foi.GolesteFiltrulRezultate                 ' sub un filtru, End(xlUp) s-ar opri la ultimul rand vizibil
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r <= Foi.RAND_CAP_REZ Then r = Foi.RAND_CAP_REZ + 1
    ' numarul ca text: altfel Excel il face numar (fara zerourile din fata, 0070232013 -> 70232013)
    ' si il aliniaza la dreapta, la capatul coloanei late, unde nu se mai vede
    ws.Cells(r, Foi.R_NUMAR).NumberFormat = "@"
    ws.Cells(r, Foi.R_NUMAR).HorizontalAlignment = xlLeft
    ws.Cells(r, 1).Resize(1, Foi.R_NR_COL).Value = Array(Now, mSistem, mCale, tip, numar, _
        IIf(Len(tic) > 0, tic, RezultateLogica.FARA_TICHET))
    ws.Rows(r).AutoFit
End Sub

Private Sub ScrieRezultatSigur(ByVal tip As String, ByVal numar As String, Optional ByVal tichet As String = "")
    On Error Resume Next
    ScrieRezultat tip, numar, tichet
End Sub

Private Function AFostProcesat(ByVal cale As String) As Boolean
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long, ultim As Long

    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_REZ)
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim <= Foi.RAND_CAP_REZ Then Exit Function

    v = ws.Range(ws.Cells(Foi.RAND_CAP_REZ + 1, Foi.R_FISIER), ws.Cells(ultim, Foi.R_FISIER)).Value
    If Not IsArray(v) Then
        AFostProcesat = (StrComp(CStr(v), cale, vbTextCompare) = 0)
        Exit Function
    End If
    For r = 1 To UBound(v, 1)
        If StrComp(CStr(v(r, 1)), cale, vbTextCompare) = 0 Then
            AFostProcesat = True
            Exit Function
        End If
    Next r
End Function

' Compatibilitate: butonul vechi "Pregateste foile".
Public Sub PregatesteFlux()
    Foi.PregatesteToate
End Sub
