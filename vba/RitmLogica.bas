Attribute VB_Name = "RitmLogica"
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
'  RitmLogica (v3.98) - regulile pure ale ritmului dupa SAP, fara Windows
'  si fara Excel (testate in LibreOffice: tools/test_ritm_logica.py):
'  - ce taste lucreaza doar in ecran (TAB, CTRL+TAB, textul tastat) si ce
'    taste pot trimite ecranul la server (ENTER, F-uri, sagetile in tabele);
'  - cand e gata SAP cu o tasta: a lucrat dupa ea, apoi a stat linistit, iar
'    fereastra din fata nu s-a mai schimbat (de ex. lista de istoric s-a inchis);
'  - pasul VERIFICA: valoarea asteptata, blocul de reluat si compararea cu
'    ce s-a citit din camp.
'  SapRitm (Windows) masoara; aici se decide.
' =====================================================================

' Taste care nu trimit ecranul la server: SAP doar muta cursorul sau scrie in camp.
Private Const TASTE_LOCALE As String = ";TAB;SHIFT+TAB;CTRL+TAB;CTRL+SHIFT+TAB;SHIFT+CTRL+TAB;HOME;END;LEFT;RIGHT;" & _
    "SHIFT+HOME;SHIFT+END;SHIFT+LEFT;SHIFT+RIGHT;CTRL+A;CTRL+C;CTRL+V;CTRL+X;CTRL+/;BACKSPACE;DELETE;URMATORUL;"

Public Const GATA As String = "GATA"
Public Const GATA_FARA_LUCRU As String = "GATA_FARA_LUCRU"
Public Const ASTEAPTA As String = "ASTEAPTA"
Public Const LIMITA As String = "LIMITA"

Public Const CAMP_OK As String = "OK"
Public Const CAMP_PARTIAL As String = "PARTIAL"
Public Const CAMP_ALTUL As String = "ALTUL"

Public Const FEREASTRA_STABILA_MS As Long = 30     ' fereastra din fata neschimbata atata timp
Public Const FARA_LUCRU_MS As Long = 250           ' SAP nu a lucrat deloc dupa tasta: atunci merg mai departe
Public Const LINISTE_TASTA_IMPLICITA As Long = 30  ' ms fara lucru dupa o tasta (Config LinisteTastaMs)
Public Const ASTEPTARE_TASTA_MAX As Long = 3000    ' ms, cel mult, dupa o tasta (Config AsteptareTastaMaxMs)
Public Const PRAG_OCUPAT As Double = 0.05          ' SAP ocupat = peste 5% dintr-un nucleu
Private Const PRUDENT_INMULTIT As Long = 3          ' dupa o reluare (VERIFICA): liniste de 3 ori mai lunga
Private Const PRUDENT_MINIM As Long = 100           ' si cel putin atat (ms)
Public Const PAUZA_TICHETE_IMPLICITA As Long = 1    ' v4.01: s intre doua tichete ale unei liste (Config PauzaIntreTicheteSec)
Private Const PAUZA_TICHETE_MAX As Long = 60
Public Const SERVER_NU As String = "NU"            ' v4.03: Config ServerContoare
Public Const SERVER_MASOARA As String = "MASOARA"
Public Const SERVER_DA As String = "DA"
Private Const SERVER_OP_MINIM As Long = 2          ' trimis + primit

Private Const ETICHETA_RELUARE As String = "|RELUARE:"
' v4.12: optiunile lui ASTEAPTA_SCHIMBARE (OptiuniAsteptare)
Private Const OPT_MIN As String = "MIN:"
Private Const OPT_FARA_SCB As String = "FARA_SCB:"
' Pasii pe care VERIFICA ii poate relua dupa /n: doar navigare in SAP (fara browser, tichet, fisiere, documente).
Private Const ACTIUNI_RELUABILE As String = ";TASTE;TEXT;ASTEAPTA;ASTEAPTA_SCHIMBARE;ASTEAPTA_LISTA;TASTE_PANA_LA;" & _
    "TASTE_DACA_APARE;DACA;PAUZA;VERIFICA;"

' "TAB*3" -> "TAB"; litere mari; spatiile scoase.
Private Function FaraRepetare(ByVal element As String) As String
    Dim p As Long

    element = UCase$(Trim$(element))
    p = InStr(element, "*")
    If p > 0 Then element = Left$(element, p - 1)
    FaraRepetare = Trim$(element)
End Function

' O tasta din pasi (de ex. TAB*2, CTRL+TAB, URMATORUL) lucreaza doar in ecran, fara server?
' O singura litera sau cifra (tastata) e tot in camp.
Public Function TastaLocala(ByVal element As String) As Boolean
    Dim e As String

    e = FaraRepetare(element)
    If Len(e) = 0 Then Exit Function
    If Len(e) = 1 Then
        TastaLocala = (e Like "[A-Z0-9]")
        Exit Function
    End If
    TastaLocala = (InStr(TASTE_LOCALE, ";" & e & ";") > 0)
End Function

' Toate tastele secventei sunt locale (o secventa goala nu e: nu stiu ce a facut SAP).
Public Function SecventaLocala(ByVal secventa As String) As Boolean
    Dim parti() As String
    Dim i As Long, n As Long

    parti = Split(Trim$(secventa), " ")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If Not TastaLocala(parti(i)) Then Exit Function
            n = n + 1
        End If
    Next i
    SecventaLocala = (n > 0)
End Function

' Cat din timpul unui nucleu a lucrat SAP in "ms" milisecunde (cicluri / cicluri pe ms ale unui nucleu).
Public Function ProcentOcupat(ByVal cicluri As Double, ByVal ms As Double, ByVal cicluriPeMs As Double) As Double
    If ms <= 0 Or cicluriPeMs <= 0 Or cicluri <= 0 Then Exit Function
    ProcentOcupat = cicluri / (ms * cicluriPeMs)
End Function

' v4.00: linistea ecranului ceruta inainte de pasul urmator, dupa taste care raman in ecran (TAB, text): SAP n-a avut
' drum la server, deci ajunge LinisteEcranLocalMs, daca e mai mica decat LinisteEcranMs (0 = LinisteEcranMs).
Public Function LinisteEcranLocal(ByVal linisteEcranMs As Long, ByVal localMs As Long) As Long
    If localMs > 0 And localMs < linisteEcranMs Then
        LinisteEcranLocal = localMs
    Else
        LinisteEcranLocal = linisteEcranMs
    End If
End Function

' Liniste ceruta dupa o tasta: din Config, de 3 ori (cel putin 100 ms) in modul prudent (dupa o reluare).
Public Function LinisteTasta(ByVal bazaMs As Long, ByVal prudent As Boolean) As Long
    If bazaMs <= 0 Then bazaMs = LINISTE_TASTA_IMPLICITA
    If prudent Then
        bazaMs = bazaMs * PRUDENT_INMULTIT
        If bazaMs < PRUDENT_MINIM Then bazaMs = PRUDENT_MINIM
    End If
    LinisteTasta = bazaMs
End Function

' E gata SAP cu tasta trimisa?
'   msDeLaTasta: de cand a plecat tasta; msLiniste: de cand SAP n-a mai lucrat (sau de la tasta);
'   msFereastra: de cand fereastra din fata e aceeasi (lista de istoric inchisa / deschisa);
'   aLucrat: SAP a lucrat dupa tasta (a luat-o din coada).
' GATA = a lucrat si apoi a stat linistit; GATA_FARA_LUCRU = nu a lucrat deloc FARA_LUCRU_MS;
' LIMITA = peste maxMs (merg mai departe si scriu in Log); ASTEAPTA = inca nu.
Public Function StareTasta(ByVal msDeLaTasta As Double, ByVal msLiniste As Double, ByVal msFereastra As Double, _
                           ByVal aLucrat As Boolean, ByVal linisteMs As Double, ByVal maxMs As Double) As String
    If maxMs <= 0 Then maxMs = ASTEPTARE_TASTA_MAX
    If msDeLaTasta >= maxMs Then
        StareTasta = LIMITA
    ElseIf msFereastra < FEREASTRA_STABILA_MS Or msLiniste < linisteMs Then
        StareTasta = ASTEAPTA
    ElseIf aLucrat Then
        StareTasta = GATA
    ElseIf msDeLaTasta >= FARA_LUCRU_MS Then
        StareTasta = GATA_FARA_LUCRU
    Else
        StareTasta = ASTEAPTA
    End If
End Function

' VERIFICA: Valoare = textul asteptat in camp (cu {F:...}), optional "|RELUARE:<bloc>" la sfarsit.
' False = Valoare nu e buna (text gol sau bloc gol dupa RELUARE:).
Public Function DesparteVerifica(ByVal valoare As String, ByRef asteptat As String, ByRef bloc As String) As Boolean
    Dim p As Long
    Dim rest As String

    asteptat = Trim$(valoare)
    bloc = ""
    p = InStrRev(UCase$(asteptat), ETICHETA_RELUARE)
    If p > 0 Then
        rest = Mid$(asteptat, p + Len(ETICHETA_RELUARE))
        ' "|RELUARE:" din interiorul unui {F:camp|forma} nu e eticheta
        If InStr(rest, "}") = 0 Then
            bloc = Trim$(rest)
            asteptat = Trim$(Left$(asteptat, p - 1))
            If Len(bloc) = 0 Then Exit Function
        End If
    End If
    DesparteVerifica = (Len(asteptat) > 0)
End Function

' Un pas se poate relua (VERIFICA |RELUARE:): nu creeaza nimic, nu e in browser si doar navigheaza in SAP.
Public Function PasReluabil(ByVal act As String, ByVal fer As String, ByVal creeaza As String) As Boolean
    If Len(Trim$(creeaza)) > 0 Then Exit Function
    If UCase$(Trim$(fer)) = "WEB" Then Exit Function
    PasReluabil = (InStr(ACTIUNI_RELUABILE, ";" & UCase$(Trim$(act)) & ";") > 0)
End Function

' Textul din camp, pentru comparare: fara randuri noi si TAB, NBSP = spatiu, fara spatiile de la capete,
' litere mari (SAP face majuscule in multe campuri).
Public Function NormalizeazaCamp(ByVal s As String) As String
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    NormalizeazaCamp = UCase$(Trim$(s))
End Function

' OK = campul are exact valoarea; PARTIAL = are doar inceputul ei (litere pierdute: se poate scrie din nou);
' ALTUL = alt text sau gol (cursorul e in alt camp).
Public Function ComparaCamp(ByVal asteptat As String, ByVal citit As String) As String
    Dim a As String, c As String

    a = NormalizeazaCamp(asteptat)
    c = NormalizeazaCamp(citit)
    If Len(a) > 0 And a = c Then
        ComparaCamp = CAMP_OK
    ElseIf Len(c) > 0 And Len(c) < Len(a) And Left$(a, Len(c)) = c Then
        ComparaCamp = CAMP_PARTIAL
    Else
        ComparaCamp = CAMP_ALTUL
    End If
End Function

' Pentru Log: textul citit, scurt si vizibil (gol = "(gol)").
Public Function TextCititLog(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, vbCr, " "), vbLf, " "))
    If Len(s) = 0 Then
        TextCititLog = "(gol)"
    ElseIf Len(s) > 40 Then
        TextCititLog = "'" & Left$(s, 40) & "...'"
    Else
        TextCititLog = "'" & s & "'"
    End If
End Function

' Pentru Log: rezumatul asteptarilor dupa taste dintr-un pas; gol cand toate au fost scurte.
Public Function RezumatRitm(ByVal nrTaste As Long, ByVal maxMs As Double, ByVal tastaMax As String, _
                            ByVal limite As Long, ByVal faraLucru As Long, ByVal pragMs As Double) As String
    Dim s As String

    If nrTaste <= 0 Then Exit Function
    If maxMs < pragMs And limite = 0 And faraLucru = 0 Then Exit Function
    s = "ritm SAP: " & nrTaste & IIf(nrTaste = 1, " tasta", " taste") & ", cel mai lung " & _
        Format$(maxMs / 1000#, "0.00") & " s" & IIf(Len(tastaMax) > 0, " (dupa " & tastaMax & ")", "")
    If limite > 0 Then s = s & "; " & limite & " peste limita (SAP lent)"
    If faraLucru > 0 Then s = s & "; " & faraLucru & " fara lucru vazut la SAP"
    RezumatRitm = s
End Function

' v4.01: pauza dintre doua tichete ale unei liste (Config PauzaIntreTicheteSec, secunde intregi): 0..60;
' gol sau text = PAUZA_TICHETE_IMPLICITA. Cat dureaza pauza, OPRESTE opreste lista curat intre tichete.
Public Function PauzaIntreTichete(ByVal text As String) As Long
    Dim t As String
    Dim n As Double

    t = Trim$(text)
    If Len(t) = 0 Or Not IsNumeric(t) Then
        PauzaIntreTichete = PAUZA_TICHETE_IMPLICITA
        Exit Function
    End If
    n = Val(Replace(t, ",", "."))
    If n < 0 Then n = 0
    If n > PAUZA_TICHETE_MAX Then n = PAUZA_TICHETE_MAX
    PauzaIntreTichete = CLng(Int(n))
End Function

' v4.03: Config ServerContoare: NU, MASOARA (implicit: doar scrie in Log) sau DA (le si foloseste la asteptari).
Public Function ModServer(ByVal text As String) As String
    Select Case UCase$(Trim$(text))
        Case SERVER_NU
            ModServer = SERVER_NU
        Case SERVER_DA
            ModServer = SERVER_DA
        Case Else
            ModServer = SERVER_MASOARA
    End Select
End Function

' v4.03: dupa o tasta trimisa serverului (ENTER, F-uri), contoarele "alte I/O" ale SAP Logon (pe acolo trece
' reteaua, Winsock) arata cererea si raspunsul: cel putin doua operatii (trimis + primit) si octeti.
Public Function RaspunsServer(ByVal opAlte As Double, ByVal octetiAlte As Double) As Boolean
    RaspunsServer = (opAlte >= SERVER_OP_MINIM And octetiAlte > 0)
End Function

' v4.03: serverul a raspuns si de linisteMs nu mai vine nimic (nici retea, nici fisiere).
Public Function ServerLinistit(ByVal raspuns As Boolean, ByVal msDeLaUltimaIO As Double, ByVal linisteMs As Long) As Boolean
    ServerLinistit = raspuns And linisteMs > 0 And msDeLaUltimaIO >= linisteMs
End Function

' v4.03: randul din Log dupa o tasta trimisa serverului (secunde de la tasta; sRaspuns < 0 = niciun raspuns vazut).
Public Function TextServer(ByVal tasta As String, ByVal sRaspuns As Double, ByVal sUltimaIO As Double, ByVal sAcum As Double, _
                           ByVal opAlte As Double, ByVal octAlte As Double, ByVal opCit As Double, ByVal octCit As Double, _
                           ByVal opScr As Double, ByVal octScr As Double) As String
    Dim s As String

    s = "server dupa " & tasta & ": "
    If sRaspuns >= 0 Then
        s = s & "raspuns la " & Format$(sRaspuns, "0.00") & " s"
    Else
        s = s & "niciun raspuns vazut"
    End If
    If opAlte + opCit + opScr > 0 Then
        s = s & ", ultima I/O la " & Format$(sUltimaIO, "0.00") & " s"
    Else
        s = s & ", fara I/O"
    End If
    s = s & ", acum " & Format$(sAcum, "0.00") & " s (alte I/O +" & CStr(opAlte) & " / " & Octeti(octAlte) & _
        "; citiri +" & CStr(opCit) & " / " & Octeti(octCit) & "; scrieri +" & CStr(opScr) & " / " & Octeti(octScr) & ")"
    TextServer = s
End Function

Private Function Octeti(ByVal n As Double) As String
    If n < 1024 Then
        Octeti = CStr(n) & " B"
    Else
        Octeti = Format$(n / 1024, "0.0") & " KB"
    End If
End Function

' ---------------------------------------------------------------------
'  v4.12: ASTEAPTA_SCHIMBARE = liniste[|rezerva][|MIN:<px>][|FARA_SCB:<bloc>], sau liniste|0|titlu popup.
'  MIN:<px>  = dupa ce SAP a terminat, ecranul trebuie sa se fi schimbat cel putin atatia pixeli fata de
'              inainte de ultima tasta (un tab nou deschis: zeci de mii de pixeli; un mesaj de eroare jos:
'              cateva mii). Mai putin = tastele nu au deschis ce trebuia.
'  FARA_SCB:<bloc> = (PT, cu MIN) atunci SCB Ind. e gri: iesire fara salvare (/n) si blocul <bloc> de la
'              inceput, fara SCB. Fara FARA_SCB: oprire inainte de salvare.
'  False = valoare gresita.
' ---------------------------------------------------------------------
Public Function OptiuniAsteptare(ByVal valoare As String, ByRef liniste As Long, ByRef rezerva As Long, _
                                 ByRef popup As String, ByRef minPx As Long, ByRef blocFaraScb As String) As Boolean
    Dim parti() As String
    Dim i As Long
    Dim p As String, u As String

    liniste = 0
    rezerva = 0
    popup = ""
    minPx = 0
    blocFaraScb = ""
    valoare = Trim$(valoare)
    If Len(valoare) = 0 Then
        OptiuniAsteptare = True
        Exit Function
    End If
    parti = Split(valoare, "|")
    For i = 0 To UBound(parti)
        p = Trim$(parti(i))
        u = UCase$(p)
        If i <= 1 Then
            If Len(p) = 0 Or Not EsteNumarIntreg(p) Then Exit Function
            If i = 0 Then liniste = CLng(p) Else rezerva = CLng(p)
        ElseIf Left$(u, Len(OPT_MIN)) = OPT_MIN Then
            If minPx > 0 Or Not EsteNumarIntreg(Mid$(p, Len(OPT_MIN) + 1)) Then Exit Function
            minPx = CLng(Mid$(p, Len(OPT_MIN) + 1))
            If minPx <= 0 Then Exit Function
        ElseIf Left$(u, Len(OPT_FARA_SCB)) = OPT_FARA_SCB Then
            If Len(blocFaraScb) > 0 Then Exit Function
            blocFaraScb = Trim$(Mid$(p, Len(OPT_FARA_SCB) + 1))
            If Len(blocFaraScb) = 0 Then Exit Function
        ElseIf i = 2 And UBound(parti) = 2 Then
            popup = p
            If Len(popup) = 0 Or liniste <= 0 Or rezerva <> 0 Then Exit Function
        Else
            Exit Function
        End If
    Next i
    ' MIN cere o rezerva (altfel, fara schimbare, pasul ar astepta pana la Timeout); FARA_SCB cere MIN
    If minPx > 0 And rezerva <= 0 Then Exit Function
    If Len(blocFaraScb) > 0 And minPx = 0 Then Exit Function
    OptiuniAsteptare = True
End Function

' v4.12: schimbarea masurata (px; < 0 = nemasurata: alta fereastra, fara copia de dinainte) e sub MIN?
' Doar cand SAP a terminat ("liniste") sau nu s-a vazut nimic ("rezerva"); cu alta fereastra in fata, nu.
Public Function SchimbareSubMinim(ByVal px As Long, ByVal minPx As Long, ByVal stare As String) As Boolean
    If minPx <= 0 Or px < 0 Then Exit Function
    If stare <> "liniste" And stare <> "rezerva" Then Exit Function
    SchimbareSubMinim = (px < minPx)
End Function

Private Function EsteNumarIntreg(ByVal s As String) As Boolean
    Dim i As Long

    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 9 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    EsteNumarIntreg = True
End Function
