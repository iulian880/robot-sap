Attribute VB_Name = "SapNavigare"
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
'  SapNavigare - gaseste fereastra SAP, asteapta un ecran dupa titlu
'  si trimite taste doar cand ecranul asteptat este in prim-plan.
'
'  Titlul asteptat este un fragment ("Create Sales"); se pot da mai
'  multe variante despartite prin |. Nu conteaza literele mari/mici.
' =====================================================================

' Pentru ASTEAPTA_SCHIMBARE (vezi mai jos AsteaptaSchimbare)
Private Const CAPTURA_PAS As Long = 2          ' copia ecranului la jumatate de rezolutie
Private Const PRAG_SCHIMBARE As Long = 50      ' puncte diferite = "ecranul s-a schimbat" (~200 pixeli)
Private Const FARA_LIMITA As Long = 2147483647 ' numara toate punctele diferite (pentru Log)
Private Const PRAG_LINISTE As Long = 30        ' sub atat = "nemiscat" (cursorul de text clipeste)
Private Const LINISTE_IMPLICITA As Long = 800  ' ms
Private Const SRCCOPY As Long = &HCC0020
Private Const CAPTUREBLT As Long = &H40000000  ' include meniurile si ferestrele transparente
Private Const COLORONCOLOR As Long = 3
Private Const IDC_WAIT As Long = 32514
Private Const IDC_APPSTARTING As Long = 32650

Private mBaza() As Long             ' cum arata fereastra chiar inainte de ultima tasta
Private mBazaW As Long
Private mBazaHt As Long
Private mBazaHwnd As LongPtr
Private mBazaValida As Boolean
Private mIstoricBaza As RECTAPI      ' zona listei TypeAhead din amprenta, in pixeli de captura
Private mCerere As Boolean          ' Flux cere amprenta: urmatorul pas este ASTEAPTA_SCHIMBARE
Private mCursorAsteptare As LongPtr
Private mCursorPornire As LongPtr

' Starea mouse-ului fata de fereastra SAP
Private Const CURSOR_NECUNOSCUT As Long = 0     ' mouse-ul nu e deasupra ferestrei: nu stiu daca SAP lucreaza
Private Const CURSOR_LIBER As Long = 1          ' deasupra ferestrei, sageata normala
Private Const CURSOR_OCUPAT As Long = 2         ' deasupra ferestrei, clepsidra: SAP lucreaza
Private Const LINISTE_MAX_CU_CURSOR As Long = 500   ' ms: cand vad clepsidra, ajunge atata liniste dupa ea

Private mUltimaAsezare As Double    ' cat a durat asezarea ultimului ecran (secunde), pentru Log
Private mUltimaAsezareCum As String
Private mUltimaGasire As Double     ' cat a asteptat robotul pana a ajuns in fata fereastra pasului (s)
Private mUltimaAltaFereastra As String  ' ce era in fata intre timp, pentru Log
Private mFaraSchimbare As Boolean   ' ultima AsteaptaSchimbare a comparat ecranul si n-a vazut nimic (v3.70)
Private mUltimaSchimbarePx As Long  ' v4.12: pixelii schimbati la ultima AsteaptaSchimbare (-1 = nemasurat)

' Lista de istoric a SAP GUI (vezi EsteListaIstoric)
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Const GW_HWNDNEXT As Long = 2
Private Const GW_OWNER As Long = 4
Private Const TITLU_LISTA_ISTORIC As String = "TypeAheadPopup"
Private Declare PtrSafe Function GetLastActivePopup Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function BringWindowToTop Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AttachThreadInput Lib "user32" (ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private mListaVazuta As Long        ' de cate ori a fost lista de istoric in fata, de la ultima citire

' ---------------------------------------------------------------------
'  Asteapta pana cand fereastra din prim-plan are una din clasele date
'  si titlul contine fragmentul dat. Intoarce handle-ul ferestrei.
'  La timeout opreste robotul cu eroare (faraEroare = True: intoarce 0).
'  Lista de istoric a SAP deschisa peste ecran conteaza ca ecranul de sub ea.
' ---------------------------------------------------------------------
Public Function AsteaptaFereastra(ByVal clase As String, ByVal titluContine As String, _
                                  Optional ByVal timeoutSec As Double = -1, _
                                  Optional ByVal faraPauza As Boolean = False, _
                                  Optional ByVal asezareFixa As Boolean = False, _
                                  Optional ByVal fereastraMica As Boolean = False, _
                                  Optional ByVal faraEroare As Boolean = False) As LongPtr
    Dim t0 As Double, tCitire As Double, maxCitire As Double
    Dim h As LongPtr
    Dim pauza As Long, secRaportat As Long
    Dim potrivit As Boolean

    If timeoutSec < 0 Then timeoutSec = Setari.CfgNum("TimeoutSec")
    pauza = Setari.CfgNum("PauzaPasMs")
    ' ecranul tocmai a fost gasit "linistit" de ASTEAPTA_SCHIMBARE: nu mai e nevoie de pauza
    If faraPauza Then pauza = 0

    t0 = Cronometru()
    mUltimaGasire = 0
    mUltimaAltaFereastra = ""
    Do
        Tastatura.VerificaOprire

        ' citirea ferestrei din fata e cronometrata: daca Windows o tine, apare in Log (LENT)
        ' (lista de istoric a SAP peste ecran nu conteaza: se ia fereastra SAP de sub ea)
        tCitire = Cronometru()
        SapServer.Esantion                   ' v4.03: contoarele I/O ale SAP Logon (doar citire)
        h = FereastraDinFata()
        potrivit = False
        If h <> 0 Then
            potrivit = Potriveste(ClasaFereastra(h), clase, True) And Potriveste(TitluFereastra(h), titluContine, False)
        End If
        If Cronometru() - tCitire > maxCitire Then maxCitire = Cronometru() - tCitire

        If potrivit Then
            mUltimaGasire = Cronometru() - t0
            ' las ecranul sa se aseze (cel mult PauzaPasMs), apoi verific ca e tot acelasi
            AsteaptaAsezare h, pauza, asezareFixa, fereastraMica
            If InFata(h) Then
                If Potriveste(TitluFereastra(h), titluContine, False) Then
                    Jurnal.NotaLenta "citirea ferestrei din fata (cea mai lunga)", maxCitire
                    AsteaptaFereastra = h
                    Exit Function
                End If
            End If
        Else
            mUltimaAltaFereastra = DescrieFereastra(h)
        End If

        If Cronometru() - t0 > timeoutSec Then
            Jurnal.NotaLenta "citirea ferestrei din fata (cea mai lunga)", maxCitire
            ' pasii optionali (TASTE_DACA_APARE): fereastra n-a aparut, nu e o eroare
            If faraEroare Then Exit Function
            Err.Raise ERR_TIMEOUT, "SapNavigare", _
                "Asteptam fereastra cu clasa '" & clase & "' si titlul '" & titluContine & _
                "', dar dupa " & timeoutSec & " s in prim-plan este: " & DescrieFereastra(h) & SfatFereastra(h, clase)
        End If

        ' Panoul: ce asteapta robotul si de cat timp (cel mult o data pe secunda)
        If Int(Cronometru() - t0) <> secRaportat Then
            secRaportat = Int(Cronometru() - t0)
            Interfata.Asteptare titluContine, secRaportat, CLng(timeoutSec)
        End If
        PompaMesaje
        Sleep 50
    Loop
End Function

' ---------------------------------------------------------------------
'  Lista de istoric a SAP GUI ("TypeAheadPopup", clasa Afx:...): fereastra
'  mica de sub camp, cu valorile tastate alta data. Apare cand tastezi o
'  valoare folosita inainte si uneori ia fereastra din fata; tastele trec
'  prin ea in campul SAP (TAB o inchide si trece la campul urmator, ENTER
'  o inchide si merge mai departe). Cat e deschisa, SAP nu mai sare singur
'  in campul urmator cand valoarea umple campul (vezi tasta URMATORUL).
'  Se poate opri din SAP GUI: Options > Local Data > History > Off.
' ---------------------------------------------------------------------
Public Function EsteListaIstoric(ByVal h As LongPtr) As Boolean
    If h = 0 Then Exit Function
    If StrComp(TitluFereastra(h), TITLU_LISTA_ISTORIC, vbTextCompare) <> 0 Then Exit Function
    EsteListaIstoric = (StrComp(Left$(ClasaFereastra(h), 4), "Afx:", vbTextCompare) = 0)
End Function

' v3.98: lista de istoric deschisa peste campul din fereastra h: o inchid aducand fereastra SAP in fata (asa
' cursorul ramane in camp; TAB sau ENTER ar trece mai departe). True = in fata e fereastra h (inchisa sau nu era).
' Alta fereastra adevarata in fata (de ex. un popup SAP): nu o ating, intorc False.
Public Function InchideListaIstoric(ByVal h As LongPtr) As Boolean
    Dim f As LongPtr
    Dim t0 As Double, tCerere As Double
    Dim cerut As Boolean

    If h = 0 Then Exit Function
    t0 = Cronometru()
    Do
        f = GetForegroundWindow()
        If f = h Then
            InchideListaIstoric = True
            Exit Do
        End If
        If f <> 0 And Not EsteListaIstoric(f) Then Exit Do
        If f <> 0 And (Not cerut Or Cronometru() - tCerere >= 1) Then
            mListaVazuta = mListaVazuta + 1
            ForteazaPrimPlan h
            cerut = True
            tCerere = Cronometru()
        End If
        If Cronometru() - t0 > 3 Then Exit Do
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 20
    Loop
    If InchideListaIstoric And cerut Then SapRitm.AsteaptaGata h
End Function

' Aceeasi aplicatie (proces) ca fereastra cealalta?
Public Function AcelasiProces(ByVal a As LongPtr, ByVal b As LongPtr) As Boolean
    Dim pa As Long, pb As Long

    If a = 0 Or b = 0 Then Exit Function
    GetWindowThreadProcessId a, pa
    GetWindowThreadProcessId b, pb
    AcelasiProces = (pa <> 0 And pa = pb)
End Function

' In prim-plan este fereastra h, sau lista de istoric a SAP deschisa peste ea?
Public Function InFata(ByVal h As LongPtr) As Boolean
    Dim f As LongPtr

    If h = 0 Then Exit Function
    f = GetForegroundWindow()
    If f = h Then
        InFata = True
    ElseIf EsteListaIstoric(f) Then
        If AcelasiProces(f, h) Then
            InFata = True
            mListaVazuta = mListaVazuta + 1
        End If
    ElseIf f <> 0 And EsteBrowser(h) Then
        ' pagina din browser (pasi WEB): bara de cautare sau alt popup al aceluiasi browser
        If AcelasiProces(f, h) Then InFata = True
    End If
End Function

' Fereastra unui browser Chromium (Edge, Chrome): clasa Chrome_WidgetWin_...
Private Function EsteBrowser(ByVal h As LongPtr) As Boolean
    EsteBrowser = (Left$(ClasaFereastra(h), 17) = "Chrome_WidgetWin_")
End Function

' O clipa fara nicio fereastra in prim-plan (de ex. cand SAP inchide un popup sau isi
' reface ecranul): astept cel mult "secunde" sa revina fereastra h. True = a revenit.
' Daca in fata e alta fereastra adevarata, nu astept (False): e o schimbare reala.
Public Function RevineInFata(ByVal h As LongPtr, ByVal secunde As Double) As Boolean
    Dim t0 As Double

    If h = 0 Then Exit Function
    t0 = Cronometru()
    Do
        If InFata(h) Then
            RevineInFata = True
            Jurnal.NotaLenta "SAP fara nicio fereastra in prim-plan, am asteptat sa revina:", Cronometru() - t0, 0.1
            Exit Function
        End If
        If GetForegroundWindow() <> 0 Then Exit Function
        If Cronometru() - t0 > secunde Then Exit Function
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 50
    Loop
End Function

' Fereastra din prim-plan; daca e lista de istoric, fereastra SAP de sub ea
' (prima fereastra vizibila, cu titlu, a aceleiasi aplicatii, mai jos in stiva).
Public Function FereastraDinFata() As LongPtr
    Dim f As LongPtr, h As LongPtr
    Dim n As Long

    f = GetForegroundWindow()
    FereastraDinFata = f
    If EsteListaIstoric(f) Then
        mListaVazuta = mListaVazuta + 1
    ElseIf EsteBrowser(f) And Len(TitluFereastra(f)) = 0 Then
        ' bara de cautare (Ctrl+F) a browserului e o fereastra separata, fara titlu: conteaza
        ' pagina de sub ea (pasii WEB urmatori scriu in bara)
        h = GetWindow(f, GW_OWNER)
        If h <> 0 Then
            If IsWindowVisible(h) <> 0 And Len(TitluFereastra(h)) > 0 Then
                FereastraDinFata = h
                Exit Function
            End If
        End If
    Else
        Exit Function
    End If
    ' fereastra cu titlu de sub ea, a aceleiasi aplicatii
    h = f
    Do
        h = GetWindow(h, GW_HWNDNEXT)
        n = n + 1
        If h = 0 Or n > 500 Then Exit Do
        If IsWindowVisible(h) <> 0 Then
            If AcelasiProces(h, f) And Not EsteListaIstoric(h) Then
                If Len(TitluFereastra(h)) > 0 Then
                    FereastraDinFata = h
                    Exit Function
                End If
            End If
        End If
    Loop
End Function

' De cate ori a fost lista de istoric in fata de la ultima intrebare (si o reia de la 0).
Public Function ListaIstoricVazuta() As Long
    ListaIstoricVazuta = mListaVazuta
    mListaVazuta = 0
End Function

' In fata e o fereastra SAP de alt fel decat cere pasul (de ex. un popup cand
' pasul asteapta ecranul principal): spune cum se corecteaza pasul.
Private Function SfatFereastra(ByVal h As LongPtr, ByVal claseAsteptate As String) As String
    Dim clasa As String, fer As String

    On Error Resume Next
    If h = 0 Then Exit Function
    clasa = ClasaFereastra(h)
    If Potriveste(clasa, claseAsteptate, True) Then Exit Function    ' acelasi fel de fereastra, alt ecran
    If Potriveste(clasa, Setari.CfgOptional("PopupClase", "#32770"), True) Then
        fer = "POPUP"
    ElseIf Potriveste(clasa, Setari.CfgOptional("SapClase", "SAP_FRONTEND_SESSION"), True) Then
        fer = "SAP"
    Else
        Exit Function
    End If
    SfatFereastra = ". Daca tastele acestui pas sunt pentru fereastra din fata, pune la pas Fereastra = " & fer & _
                    " si Titlu contine = " & TitluFaraSistem(TitluFereastra(h))
End Function

' "PHL(1)/011 Choose Layout" -> "Choose Layout"
Private Function TitluFaraSistem(ByVal t As String) As String
    Dim p As Long, q As Long

    p = InStr(t, ")/")
    If p > 0 Then
        q = InStr(p, t, " ")
        If q > 0 Then t = Mid$(t, q + 1)
    End If
    TitluFaraSistem = Trim$(t)
End Function

' Ecran principal SAP cu titlul dat
Public Function AsteaptaEcran(ByVal titluContine As String, Optional ByVal timeoutSec As Double = -1) As LongPtr
    AsteaptaEcran = AsteaptaFereastra(Setari.Cfg("SapClase"), titluContine, timeoutSec)
End Function

' Popup SAP cu titlul dat
Public Function AsteaptaPopup(ByVal titluContine As String, Optional ByVal timeoutSec As Double = -1) As LongPtr
    AsteaptaPopup = AsteaptaFereastra(Setari.Cfg("PopupClase"), titluContine, timeoutSec)
End Function

' ---------------------------------------------------------------------
'  Gaseste fereastra SAP. Trebuie sa existe exact una.
' ---------------------------------------------------------------------
Public Function GasesteSap() As LongPtr
    Dim clase() As String
    Dim i As Long
    Dim total As Long
    Dim prima As LongPtr
    Dim filtru As String, sistem As String

    ' Cu S4 si PT deschise in acelasi timp, SapTitluContine (de ex.
    ' SID-ul din titlu) alege fereastra sistemului activ.
    filtru = Setari.CfgOptional("SapTitluContine", "")
    sistem = Setari.ProfilActivSigur()

    clase = Split(Setari.Cfg("SapClase"), "|")
    For i = LBound(clase) To UBound(clase)
        total = total + NumaraFerestre(Trim$(clase(i)), prima, filtru)
    Next i

    If total = 0 Then
        Err.Raise ERR_FEREASTRA, "SapNavigare", _
            "Nu gasesc nicio fereastra SAP pentru sistemul " & sistem & _
            IIf(Len(filtru) > 0, " (titlul trebuie sa contina '" & filtru & "')", "") & _
            ". Verifica ca esti logat si cheile SapClase / SapTitluContine din Config."
    End If
    If total > 1 Then
        Err.Raise ERR_FEREASTRA, "SapNavigare", _
            "Sunt " & total & " ferestre SAP pentru sistemul " & sistem & ". Lasa o singura sesiune" & _
            IIf(Len(filtru) = 0, " sau completeaza SapTitluContine in Config (de ex. SID-ul sistemului)", "") & "."
    End If

    GasesteSap = prima
End Function

' ---------------------------------------------------------------------
'  SAP nu e deschis pentru sistemul rularii (nicio fereastra SAP cu
'  SapTitluContine in titlu): il deschide din SAP Logon, lasat deschis pe
'  ecran - Ctrl+F (cautarea din lista de conexiuni), SapLogonCauta (gol =
'  SapTitluContine, de ex. PPT sau PHL), ENTER - si asteapta fereastra SAP
'  a sistemului (logarea; daca SAP cere ceva, il rezolvi tu cat asteapta).
'  DeschideSapAutomat = NU: nimic (ca inainte). True = a deschis SAP;
'  "descriere" spune ce a facut (pentru Log).
' ---------------------------------------------------------------------
' Porneste saplogon.exe (Config SapLogonCale sau locurile obisnuite) si asteapta fereastra lui
' (cel mult 30 s). 0 = nu l-am gasit sau nu a aparut.
Private Function PornesteSapLogon() As LongPtr
    Dim cale As Variant, gasit As String
    Dim t0 As Double

    For Each cale In Array(Trim$(Setari.CfgOptional("SapLogonCale", "")), _
                           Environ$("ProgramFiles(x86)") & "\SAP\FrontEnd\SAPgui\saplogon.exe", _
                           Environ$("ProgramFiles") & "\SAP\FrontEnd\SAPGUI\saplogon.exe")
        If Len(cale) > 0 Then
            If Len(Dir$(CStr(cale))) > 0 Then
                gasit = CStr(cale)
                Exit For
            End If
        End If
    Next cale
    If Len(gasit) = 0 Then Exit Function
    Interfata.Stare "Pornesc SAP Logon..."
    Jurnal.Scrie "Flux", "SAP Logon nu era pe ecran: il pornesc (" & gasit & ")"
    Shell """" & gasit & """", vbNormalFocus
    t0 = Cronometru()
    Do
        PornesteSapLogon = FereastraSapLogon()
        If PornesteSapLogon <> 0 Then
            AsteaptaMs 1000                        ' lista de sisteme se incarca dupa fereastra
            Exit Function
        End If
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 200
    Loop While Cronometru() - t0 < 30
End Function

Public Function DeschideSistemDacaLipseste(ByRef descriere As String) As Boolean
    Dim filtru As String, cauta As String, sistem As String
    Dim clase() As String
    Dim i As Long, total As Long
    Dim prima As LongPtr, hLogon As LongPtr, hTinta As LongPtr
    Dim t0 As Double, tStare As Double, limita As Double

    descriere = ""
    If Not Setari.CfgBoolOptional("DeschideSapAutomat", True) Then Exit Function
    sistem = Setari.ProfilActiv()
    filtru = Trim$(Setari.CfgOptional("SapTitluContine", ""))
    cauta = Trim$(Setari.CfgOptional("SapLogonCauta", ""))
    If Len(cauta) = 0 Then cauta = filtru
    If Len(cauta) = 0 Then Exit Function                 ' nu stiu ce sistem sa caut in SAP Logon

    clase = Split(Setari.Cfg("SapClase"), "|")
    If NumarFerestreSap(clase, filtru, prima) > 0 Then Exit Function   ' deja deschis

    hLogon = FereastraSapLogon()
    ' SAP Logon inchis sau doar in bara de langa ceas: il pornesc (saplogon.exe aduce si fereastra
    ' unui SAP Logon deja pornit)
    If hLogon = 0 Then hLogon = PornesteSapLogon()
    If hLogon = 0 Then
        Err.Raise ERR_FEREASTRA, "SapNavigare", _
            "SAP nu e deschis pentru sistemul " & sistem & IIf(Len(filtru) > 0, " (nicio fereastra cu '" & filtru & "' in titlu)", "") & _
            ", si nu am putut porni nici SAP Logon (saplogon.exe; Config SapLogonCale)." & vbCrLf & _
            "Deschide tu SAP Logon sau SAP si apasa din nou PORNESTE."
    End If

    Interfata.Stare "Deschid " & cauta & " din SAP Logon..."
    If IsIconic(hLogon) <> 0 Then ShowWindow hLogon, SW_RESTORE
    ForteazaPrimPlan hLogon
    t0 = Cronometru()
    Do While GetForegroundWindow() <> hLogon
        Tastatura.VerificaOprire
        If Cronometru() - t0 > 5 Then
            Err.Raise ERR_FEREASTRA, "SapNavigare", _
                "Nu am putut aduce SAP Logon in prim-plan. Acum este: " & DescrieFereastra(GetForegroundWindow())
        End If
        PompaMesaje
        Sleep 50
    Loop
    AsteaptaMs 300

    ' Ctrl+F: cautarea din SAP Logon; tastele merg in fereastra din fata a SAP Logon
    Tastatura.ApasaTaste "CTRL+F", hLogon
    AsteaptaMs 500
    hTinta = GetForegroundWindow()
    If hTinta = 0 Or Not AcelasiProces(hTinta, hLogon) Then hTinta = hLogon
    ' ce era scris in cautare (de la ultima data) se selecteaza si se inlocuieste
    Tastatura.ApasaTaste "HOME SHIFT+END", hTinta
    If Not Tastatura.TasteazaText(cauta, hTinta) Then
        Clipboard.Pune cauta
        Tastatura.ApasaTaste "CTRL+V", hTinta
    End If
    AsteaptaMs 500
    Tastatura.ApasaTaste "ENTER", hTinta

    ' fereastra SAP a sistemului (dupa logare titlul are SID-ul, de ex. PPT(1)/011 SAP Easy Access)
    limita = Val(Setari.CfgOptional("TimeoutLogonSec", "90"))
    If limita <= 0 Then limita = 90
    t0 = Cronometru()
    tStare = 0
    Do
        Tastatura.VerificaOprire
        prima = 0
        total = NumarFerestreSap(clase, filtru, prima)
        If total > 0 Then Exit Do
        If Cronometru() - t0 > limita Then
            Err.Raise ERR_TIMEOUT, "SapNavigare", _
                "Am cautat '" & cauta & "' in SAP Logon si am apasat ENTER, dar in " & limita & " s nu a aparut nicio fereastra SAP" & _
                IIf(Len(filtru) > 0, " cu '" & filtru & "' in titlu", "") & ". Acum in fata: " & DescrieFereastra(GetForegroundWindow()) & "." & vbCrLf & _
                "Verifica in SAP Logon numele conexiunii (Config: SapLogonCauta) sau logarea, apoi apasa din nou PORNESTE."
        End If
        If Cronometru() - tStare >= 1 Then
            Interfata.Stare "Deschid " & cauta & " din SAP Logon: astept fereastra SAP (" & Int(Cronometru() - t0) & " s)... " & _
                            "Daca SAP cere ceva la logare, rezolva tu."
            tStare = Cronometru()
        End If
        PompaMesaje
        Sleep 250
    Loop
    descriere = "SAP Logon: am deschis " & cauta & " (Ctrl+F, " & cauta & ", ENTER) in " & Format$(Cronometru() - t0, "0.0") & _
                " s; fereastra: " & TitluFereastra(prima)
    DeschideSistemDacaLipseste = True
End Function

' Ferestrele SAP (clasele SapClase) cu filtru in titlu; prima = prima gasita.
Private Function NumarFerestreSap(ByRef clase() As String, ByVal filtru As String, ByRef prima As LongPtr) As Long
    Dim i As Long

    For i = LBound(clase) To UBound(clase)
        NumarFerestreSap = NumarFerestreSap + NumaraFerestre(Trim$(clase(i)), prima, filtru)
    Next i
End Function

' Fereastra SAP Logon de pe ecran (titlul incepe cu "SAP Logon", de ex. "SAP Logon 800"). 0 = nu e.
Private Function FereastraSapLogon() As LongPtr
    Dim h As LongPtr

    Do
        h = FindWindowExW(0, h, 0, 0)
        If h = 0 Then Exit Do
        If IsWindowVisible(h) <> 0 Then
            If StrComp(Left$(TitluFereastra(h), 9), "SAP Logon", vbTextCompare) = 0 Then
                FereastraSapLogon = h
                Exit Function
            End If
        End If
    Loop
End Function

' ---------------------------------------------------------------------
'  Aduce fereastra SAP in prim-plan. Nu trimite nicio tasta.
' ---------------------------------------------------------------------
' ---------------------------------------------------------------------
'  Fereastra h in prim-plan. Windows lasa doar programul din fata sa aduca
'  alta fereastra in fata; cand in fata e alt program (de ex. Edge-ul
'  robotului, dupa tichet), Excel se leaga scurt de el (AttachThreadInput)
'  si abia apoi cere schimbarea, altfel cererea e ignorata.
' ---------------------------------------------------------------------
Public Sub ForteazaPrimPlan(ByVal h As LongPtr)
    Dim fata As LongPtr
    Dim tFata As Long, tNoi As Long, pid As Long

    If h = 0 Then Exit Sub
    fata = GetForegroundWindow()
    If fata = h Then Exit Sub
    tNoi = GetCurrentThreadId()
    If fata <> 0 Then tFata = GetWindowThreadProcessId(fata, pid)
    If tFata <> 0 And tFata <> tNoi Then AttachThreadInput tNoi, tFata, 1
    BringWindowToTop h
    SetForegroundWindow h
    If tFata <> 0 And tFata <> tNoi Then AttachThreadInput tNoi, tFata, 0
End Sub

Public Function ActiveazaSap() As LongPtr
    Dim h As LongPtr
    Dim t0 As Double

    h = GasesteSap()
    If IsIconic(h) <> 0 Then ShowWindow h, SW_RESTORE
    ForteazaPrimPlan h

    t0 = Cronometru()
    Do While GetForegroundWindow() <> h
        Tastatura.VerificaOprire
        If Cronometru() - t0 > 1 Then ForteazaPrimPlan h      ' Windows a refuzat o data: mai incerc
        If Cronometru() - t0 > 5 Then
            Err.Raise ERR_FEREASTRA, "SapNavigare", _
                "Nu am putut aduce SAP in prim-plan. Acum este: " & DescrieFereastra(GetForegroundWindow())
        End If
        PompaMesaje
        Sleep 50
    Loop

    ActiveazaSap = h
End Function

' ---------------------------------------------------------------------
'  Pas cu pas: dupa butonul din Excel, fereastra SAP inapoi in fata - sau
'  popup-ul ei deschis (fereastra mica de deasupra), daca e unul.
' ---------------------------------------------------------------------
Public Sub ActiveazaSapCuPopup()
    Dim h As LongPtr, p As LongPtr
    Dim t0 As Double

    h = GasesteSap()
    If IsIconic(h) <> 0 Then ShowWindow h, SW_RESTORE
    p = GetLastActivePopup(h)
    If p = 0 Then p = h
    If IsWindowVisible(p) = 0 Then p = h
    ' deja in fata (sau lista de istoric a SAP peste ea): nu o reactivez. SetForegroundWindow ar
    ' inchide lista de istoric, iar cursorul ar ramane in camp fara saltul automat al SAP: textul
    ' si tastele urmatoare ar ajunge tot in campul acela (de ex. Sales Organization, SCB Ind.).
    If InFata(p) Then Exit Sub
    ForteazaPrimPlan p
    t0 = Cronometru()
    Do While GetForegroundWindow() <> p
        Tastatura.VerificaOprire
        If Cronometru() - t0 > 1 Then ForteazaPrimPlan p
        If Cronometru() - t0 > 5 Then
            Err.Raise ERR_FEREASTRA, "SapNavigare", _
                "Nu am putut aduce SAP in prim-plan. Acum este: " & DescrieFereastra(GetForegroundWindow())
        End If
        PompaMesaje
        Sleep 50
    Loop
End Sub

' ---------------------------------------------------------------------
'  Trimite taste, dar numai dupa ce ecranul asteptat este in prim-plan.
' ---------------------------------------------------------------------
Public Sub Trimite(ByVal secventa As String, ByVal titluContine As String, Optional ByVal pas As String = "")
    Dim h As LongPtr

    h = AsteaptaEcran(titluContine)
    Jurnal.Scrie pas, "", secventa
    Tastatura.ApasaTaste secventa, h
End Sub

' La fel, pentru un popup.
Public Sub TrimiteInPopup(ByVal secventa As String, ByVal titluContine As String, Optional ByVal pas As String = "")
    Dim h As LongPtr

    h = AsteaptaPopup(titluContine)
    Jurnal.Scrie pas, "(popup)", secventa
    Tastatura.ApasaTaste secventa, h
End Sub

' ---------------------------------------------------------------------
'  Lipeste un text (Ctrl+V) in campul curent al ecranului asteptat.
' ---------------------------------------------------------------------
Public Sub Lipeste(ByVal text As String, ByVal titluContine As String, Optional ByVal pas As String = "")
    Dim h As LongPtr

    h = AsteaptaEcran(titluContine)
    Clipboard.Pune text
    Jurnal.Scrie pas, "text: " & Left$(text, 80), "CTRL+V"
    Tastatura.ApasaTaste "CTRL+V", h
End Sub

' ---------------------------------------------------------------------
'  Trimite o secventa care copiaza ceva (de ex. "HOME SHIFT+END CTRL+C")
'  si intoarce textul ajuns in clipboard.
' ---------------------------------------------------------------------
Public Function Copiaza(ByVal secventa As String, ByVal titluContine As String, Optional ByVal pas As String = "") As String
    Dim h As LongPtr
    Dim s As String

    h = AsteaptaEcran(titluContine)
    Clipboard.Goleste
    Jurnal.Scrie pas, "", secventa
    Tastatura.ApasaTaste secventa, h
    s = Clipboard.AsteaptaText(Setari.CfgNum("TimeoutSec"))
    Jurnal.Scrie pas, "copiat: " & Left$(s, 80)
    Copiaza = s
End Function

' ---------------------------------------------------------------------
'  SID-ul gresit (de ex. un sistem nou creat ca o copie a lui S4, care
'  cauta inca "PHL"): daca sistemul activ nu are nicio fereastra SAP, dar e
'  deschisa una cu un SID pe care nu il foloseste alt sistem, il propune.
'  Intreaba inainte; True = SapTitluContine s-a schimbat.
' ---------------------------------------------------------------------
Public Function OferaSid() As Boolean
    Dim profil As String, filtru As String, sid As String, titlu As String
    Dim clase() As String
    Dim i As Long, total As Long
    Dim prima As LongPtr

    On Error GoTo Gata
    profil = Setari.ProfilActiv()
    filtru = Setari.CfgOptional("SapTitluContine", "")
    If Len(filtru) = 0 Then Exit Function
    clase = Split(Setari.Cfg("SapClase"), "|")
    For i = LBound(clase) To UBound(clase)
        total = total + NumaraFerestre(Trim$(clase(i)), prima, filtru)
    Next i
    If total > 0 Then Exit Function

    sid = SidLiber(profil, titlu)
    If Len(sid) = 0 Then Exit Function
    ' doar cand SID-ul de acum e luat de la alt sistem, sau numele sistemului il contine
    If Not (FiltruAlAltuia(filtru, profil) Or InStr(1, profil, sid, vbTextCompare) > 0) Then Exit Function

    If MsgBox("Sistemul " & profil & " cauta ferestre SAP cu '" & filtru & "' in titlu, dar fereastra SAP deschisa este:" & vbCrLf & _
              "  " & titlu & vbCrLf & vbCrLf & _
              "Pun SapTitluContine = " & sid & " pentru sistemul " & profil & " (foaia Config)?", _
              vbYesNo + vbQuestion + vbSystemModal, "Robot SAP - SID") <> vbYes Then Exit Function
    Setari.CfgSetPentruProfil "SapTitluContine", profil, sid
    Setari.InvalideazaCache
    Jurnal.Scrie "SID", "SapTitluContine = " & sid & " pentru " & profil & " (fereastra: " & titlu & ")"
    OferaSid = True
Gata:
End Function

' SID-ul unei ferestre SAP deschise pe care nu il foloseste niciun alt sistem decat "profil"
' (exact unul; altfel ""). "titlu" = titlul ferestrei.
Public Function SidLiber(ByVal profil As String, ByRef titlu As String) As String
    Dim clase() As String
    Dim clasa As String, t As String, s As String, gasit As String, titluGasit As String
    Dim i As Long
    Dim h As LongPtr

    On Error GoTo Gata
    clase = Split(Setari.Cfg("SapClase"), "|")
    For i = LBound(clase) To UBound(clase)
        clasa = Trim$(clase(i))
        h = 0
        Do
            h = FindWindowExW(0, h, StrPtr(clasa), 0)
            If h = 0 Then Exit Do
            If IsWindowVisible(h) <> 0 Then
                t = TitluFereastra(h)
                s = InterpretorLogica.SidDinTitlu(t)
                If Len(s) > 0 Then
                    If Not SidAlAltuia(t, profil) Then
                        If Len(gasit) > 0 And StrComp(gasit, s, vbTextCompare) <> 0 Then Exit Function   ' mai multe: nu ghicesc
                        gasit = s
                        titluGasit = t
                    End If
                End If
            End If
        Loop
    Next i
    SidLiber = gasit
    titlu = titluGasit
Gata:
End Function

' Titlul se potriveste cu SapTitluContine al altui sistem?
Private Function SidAlAltuia(ByVal titlu As String, ByVal profil As String) As Boolean
    Dim p As Variant
    Dim f As String

    For Each p In Setari.Profile()
        If StrComp(CStr(p), profil, vbTextCompare) <> 0 Then
            f = Setari.ValoarePentruProfil("SapTitluContine", CStr(p))
            If Len(f) > 0 Then
                If Potriveste(titlu, f, False) Then
                    SidAlAltuia = True
                    Exit Function
                End If
            End If
        End If
    Next p
End Function

' Acelasi SapTitluContine il are si alt sistem (copiat la "+ Sistem nou")?
Private Function FiltruAlAltuia(ByVal filtru As String, ByVal profil As String) As Boolean
    Dim p As Variant

    For Each p In Setari.Profile()
        If StrComp(CStr(p), profil, vbTextCompare) <> 0 Then
            If StrComp(Setari.ValoarePentruProfil("SapTitluContine", CStr(p)), filtru, vbTextCompare) = 0 Then
                FiltruAlAltuia = True
                Exit Function
            End If
        End If
    Next p
End Function

' =====================================================================
'  ASTEAPTA_SCHIMBARE - asteapta cat lucreaza SAP, in loc de o PAUZA fixa.
'  Folosita la ecranele al caror titlu NU se schimba cat lucreaza SAP
'  (crearea comenzilor, facturarea, V.21, F3 pe acelasi ecran).
'
'  1. Chiar inainte de ULTIMA tasta a pasului anterior, robotul face o
'     copie a ferestrei (amprenta). TAB-urile de dinainte nu conteaza.
'  2. Asteapta ca fereastra sa se schimbe fata de amprenta (cel putin
'     ~200 de pixeli: un numar nou intr-o celula, o iconita, un mesaj).
'     In Log scrie cati pixeli s-au schimbat, ca pragul sa se poata
'     potrivi dupa ecranele reale.
'  3. Apoi asteapta ca fereastra sa stea nemiscata "liniste" ms.
'  4. Cat timp mouse-ul e deasupra SAP si arata clepsidra, SAP inca
'     lucreaza: robotul asteapta, chiar daca ecranul nu se misca.
'  5. Daca nu se schimba nimic vizibil in "rezerva" ms (pauza veche),
'     merge mai departe ca la PAUZA. Nu e niciodata mai strict decat
'     pauza fixa pe care o inlocuieste.
'  Doar citeste ecranul; nu trimite nicio tasta.
' =====================================================================

' Flux anunta dinainte daca urmatorul pas este ASTEAPTA_SCHIMBARE.
Public Sub CereAmprenta(ByVal ceruta As Boolean)
    mCerere = ceruta
    mBazaValida = False
End Sub

Public Function AmprentaCeruta() As Boolean
    AmprentaCeruta = mCerere
End Function

' Apelata din Tastatura.ApasaTaste chiar inainte de ultima tasta.
Public Sub RetineAmprenta(ByVal h As LongPtr)
    Dim t As Double
    Dim istoric As LongPtr
    Dim r As RECTAPI, lista As RECTAPI

    t = Cronometru()
    mCerere = False
    mBazaValida = Captura(h, mBaza, mBazaW, mBazaHt)
    mBazaHwnd = h
    mIstoricBaza.Right = 0
    istoric = GetForegroundWindow()
    If EsteListaIstoric(istoric) Then
        If GetWindowRect(h, r) <> 0 And GetWindowRect(istoric, lista) <> 0 Then
            mIstoricBaza.Left = Application.Max(0, (lista.Left - r.Left) \ CAPTURA_PAS)
            mIstoricBaza.Top = Application.Max(0, (lista.Top - r.Top) \ CAPTURA_PAS)
            mIstoricBaza.Right = Application.Min(mBazaW, (lista.Right - r.Left + CAPTURA_PAS - 1) \ CAPTURA_PAS)
            mIstoricBaza.Bottom = Application.Min(mBazaHt, (lista.Bottom - r.Top + CAPTURA_PAS - 1) \ CAPTURA_PAS)
        End If
    End If
    Jurnal.NotaLenta "copia ecranului inainte de tasta", Cronometru() - t
End Sub

' Intoarce: "liniste" (SAP a terminat), "rezerva" (nimic vizibil; s-a asteptat
' pauza veche) sau "fereastra" (a aparut alta fereastra in fata).
' "descriere" spune ce s-a intamplat, pentru Log.
Public Function AsteaptaSchimbare(ByVal h As LongPtr, ByVal linisteMs As Long, ByVal rezervaMs As Long, _
                                  ByVal timeoutSec As Double, Optional ByRef descriere As String, _
                                  Optional ByVal plafonCuCursorMs As Long = 500, _
                                  Optional ByVal popupAsteptat As String = "", _
                                  Optional ByVal panaLaTimeout As Boolean = False) As String
    Dim curent() As Long, anterior() As Long
    Dim wC As Long, hC As Long, wA As Long, hA As Long
    Dim t0 As Double, acum As Double, tLiniste As Double, tSchimbare As Double
    Dim schimbat As Boolean, ocupat As Boolean, vazutOcupat As Boolean, cuBaza As Boolean
    Dim stare As String, masura As String
    Dim dif As Long, maxDif As Long
    Dim sc As Long, linisteNecesara As Long
    Dim maxLucru As Double
    Dim bazaAltaFereastra As Boolean, strict As Boolean

    If timeoutSec < 0 Then timeoutSec = Setari.CfgNum("TimeoutSec")
    If linisteMs <= 0 Then linisteMs = LINISTE_IMPLICITA
    cuBaza = mBazaValida And (mBazaHwnd = h)
    bazaAltaFereastra = mBazaValida And (mBazaHwnd <> h)
    strict = (Len(popupAsteptat) > 0)
    mFaraSchimbare = False
    mUltimaSchimbarePx = -1
    mBazaValida = False
    mCerere = False
    t0 = Cronometru()

    If Not Captura(h, anterior, wA, hA) Then
        If strict Then Err.Raise ERR_FEREASTRA, "SapNavigare", "Nu pot citi ecranul SAP dupa validarea clientului."
        ' nu pot citi ecranul: ma port exact ca pauza veche
        AsteaptaMs IIf(rezervaMs > 0, rezervaMs, linisteMs)
        descriere = "nu pot citi ecranul; am asteptat " & IIf(rezervaMs > 0, rezervaMs, linisteMs) & " ms (ca PAUZA)"
        AsteaptaSchimbare = "rezerva"
        Exit Function
    End If

    If strict And Not cuBaza Then
        Err.Raise ERR_FEREASTRA, "SapNavigare", "Lipseste imaginea de dinainte de ENTER. Reia de la pasul de validare a clientului."
    End If
    If cuBaza Then
        If strict Then IgnoraIstoricInAmprenta anterior, wA, hA
        dif = Diferente(anterior, wA, hA, mBaza, mBazaW, mBazaHt, FARA_LIMITA)
        maxDif = dif
        schimbat = (dif >= PRAG_SCHIMBARE)
    Else
        ' fara amprenta de dinainte (pas anterior fara taste, sau alta fereastra): astept doar linistea
        schimbat = True
    End If
    tSchimbare = t0
    tLiniste = t0

    Do
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 60
        acum = Cronometru()

        If Not InFata(h) Then
            If strict And Not EstePopupAsteptat(FereastraDinFata(), popupAsteptat) Then
                tLiniste = acum
                GoTo VerificaTimp
            End If
            stare = "fereastra"
            Exit Do
        End If
        If Not Captura(h, curent, wC, hC) Then
            If strict Then Err.Raise ERR_FEREASTRA, "SapNavigare", "Nu pot citi ecranul SAP in timpul validarii clientului."
            stare = "fereastra"
            Exit Do
        End If
        If strict Then IgnoraIstoricInAmprenta curent, wC, hC
        sc = StareCursor(h)
        ocupat = (sc = CURSOR_OCUPAT)
        If ocupat Then vazutOcupat = True
        ' cu mouse-ul pe SAP vad clepsidra, deci ajunge o liniste scurta dupa ce dispare
        linisteNecesara = linisteMs
        If sc <> CURSOR_NECUNOSCUT And linisteNecesara > plafonCuCursorMs Then linisteNecesara = plafonCuCursorMs
        ' v4.03 (ServerContoare = DA): raspunsul serverului vazut in contoarele I/O tine locul clepsidrei
        If sc = CURSOR_NECUNOSCUT And schimbat And linisteNecesara > plafonCuCursorMs And SapRitm.CuProcesor() Then
            If SapServer.RaspunsGata(plafonCuCursorMs) Then linisteNecesara = plafonCuCursorMs
        End If

        If Not schimbat Then
            dif = Diferente(curent, wC, hC, mBaza, mBazaW, mBazaHt, FARA_LIMITA)
            If dif > maxDif Then maxDif = dif
            If dif >= PRAG_SCHIMBARE Or (vazutOcupat And Not ocupat) Then
                schimbat = True
                tSchimbare = acum
                tLiniste = acum
            ElseIf Not ocupat And rezervaMs > 0 And Not panaLaTimeout And (acum - t0) * 1000# >= rezervaMs Then
                stare = "rezerva"
                mFaraSchimbare = True          ' ecranul comparat cu cel de dinainte de tasta: nimic peste prag
                Exit Do
            End If
        ElseIf ocupat Then
            tLiniste = acum
        ElseIf Diferente(curent, wC, hC, anterior, wA, hA, PRAG_LINISTE) >= PRAG_LINISTE Then
            tLiniste = acum
        ElseIf SapRitm.Ocupat(h) Then
            tLiniste = acum                 ' v3.98: firul SAP inca lucreaza pe procesor
        ElseIf (acum - tLiniste) * 1000# >= linisteNecesara Then
            stare = "liniste"
            Exit Do
        End If

        anterior = curent
        wA = wC
        hA = hC
        ' cat a stat Excel fara sa se poata redesena: captura + comparare
        If Cronometru() - acum > maxLucru Then maxLucru = Cronometru() - acum

VerificaTimp:
        If acum - t0 > timeoutSec Then
            If panaLaTimeout And Not schimbat And Not vazutOcupat Then
                ' v3.70: dupa un pas care creeaza facturi, "nimic" se decide abia la Timeout sec al pasului
                ' (o facturare lunga, cu mouse-ul in alta parte, nu arata clepsidra si poate depasi rezerva).
                ' Cu clepsidra vazuta pana la capat SAP inca lucreaza: ERR_TIMEOUT de mai jos, nu "nimic".
                stare = "rezerva"
                mFaraSchimbare = True
                Exit Do
            End If
            Jurnal.NotaLenta "captura + comparare ecran (cea mai lunga)", maxLucru
            Err.Raise ERR_TIMEOUT, "SapNavigare", _
                IIf(schimbat, "Ecranul SAP nu s-a linistit in " & timeoutSec & " s" & IIf(vazutOcupat, " (SAP arata inca clepsidra)", "") & ".", _
                              "Ecranul SAP nu s-a schimbat in " & timeoutSec & " s dupa ultimele taste.") & _
                " Mareste Timeout sec la acest pas."
        End If
    Loop

    Jurnal.NotaLenta "captura + comparare ecran (cea mai lunga)", maxLucru

    ' cati pixeli s-au schimbat fata de ecranul de dinainte de tasta (pentru potrivirea pragului)
    If bazaAltaFereastra Then
        masura = "fara amprenta: alta fereastra decat inainte de tasta (popup aparut sau inchis)"
    ElseIf Not cuBaza Then
        masura = "fara amprenta: pasul anterior nu a avut taste"
    ElseIf stare = "liniste" Then
        dif = Diferente(curent, wC, hC, mBaza, mBazaW, mBazaHt, FARA_LIMITA)
        masura = "schimbare " & Pixeli(dif) & " fata de inainte de tasta"
        mUltimaSchimbarePx = PixeliNumar(dif)
    Else
        masura = "cea mai mare schimbare vazuta " & Pixeli(maxDif)
        If stare = "rezerva" Then mUltimaSchimbarePx = PixeliNumar(maxDif)
    End If
    masura = masura & "; prag " & Pixeli(PRAG_SCHIMBARE)

    SapServer.Esantion
    Select Case stare
        Case "liniste"
            descriere = "SAP a terminat dupa " & Format$(acum - t0, "0.0") & " s (schimbare la " & _
                        Format$(tSchimbare - t0, "0.0") & " s, apoi " & linisteNecesara & " ms nemiscat" & _
                        IIf(sc <> CURSOR_NECUNOSCUT, ", mouse pe SAP", ", mouse in alta parte") & ")"
        Case "rezerva"
            If panaLaTimeout Then
                descriere = "nicio schimbare peste prag in " & Format$(acum - t0, "0.0") & " s (dupa pasul care creeaza facturi " & _
                            "am asteptat cat Timeout sec al pasului)"
            Else
                descriere = "nicio schimbare peste prag in " & Format$(rezervaMs / 1000#, "0.0") & " s: continui ca PAUZA"
            End If
        Case "fereastra"
            descriere = "a aparut alta fereastra dupa " & Format$(acum - t0, "0.0") & " s"
    End Select
    descriere = CuServer(descriere)                 ' v4.03
    descriere = descriere & "  |  " & masura
    If vazutOcupat Then descriere = descriere & "; clepsidra SAP vazuta"
    AsteaptaSchimbare = stare
End Function

' True daca ultima AsteaptaSchimbare a comparat ecranul cu cel de dinainte de tasta si nu a
' vazut nicio schimbare pana la rezerva (nu si cand ecranul nu s-a putut citi). v3.70
Public Function UltimaAsteptareFaraSchimbare() As Boolean
    UltimaAsteptareFaraSchimbare = mFaraSchimbare
End Function

Public Function EstePopupAsteptat(ByVal h As LongPtr, ByVal titlu As String) As Boolean
    If h = 0 Or Len(titlu) = 0 Then Exit Function
    EstePopupAsteptat = Potriveste(ClasaFereastra(h), Setari.Cfg("PopupClase"), True) And _
                         Potriveste(TitluFereastra(h), titlu, False)
End Function

' Inchiderea selectorului dupa ENTER nu confirma singura incarcarea clientului.
Private Sub IgnoraIstoricInAmprenta(ByRef pixeli() As Long, ByVal w As Long, ByVal ht As Long)
    Dim x As Long, y As Long, i As Long

    If w <> mBazaW Or ht <> mBazaHt Or mIstoricBaza.Right <= mIstoricBaza.Left Then Exit Sub
    For y = mIstoricBaza.Top To mIstoricBaza.Bottom - 1
        For x = mIstoricBaza.Left To mIstoricBaza.Right - 1
            i = y * w + x
            pixeli(i) = mBaza(i)
        Next x
    Next y
End Sub

' Copia ferestrei de pe ecran, la jumatate de rezolutie, ca tablou de culori.
Private Function Captura(ByVal h As LongPtr, ByRef pixeli() As Long, ByRef latime As Long, ByRef inaltime As Long) As Boolean
    Dim r As RECTAPI
    Dim w As Long, ht As Long
    Dim dcEcran As LongPtr, dcMem As LongPtr, bmp As LongPtr, vechi As LongPtr
    Dim bi As BITMAPINFO32

    If GetWindowRect(h, r) = 0 Then Exit Function
    w = (r.Right - r.Left) \ CAPTURA_PAS
    ht = (r.Bottom - r.Top) \ CAPTURA_PAS
    If w <= 0 Or ht <= 0 Then Exit Function

    dcEcran = GetDC(0)
    If dcEcran = 0 Then Exit Function
    dcMem = CreateCompatibleDC(dcEcran)
    bmp = CreateCompatibleBitmap(dcEcran, w, ht)
    vechi = SelectObject(dcMem, bmp)
    SetStretchBltMode dcMem, COLORONCOLOR
    StretchBlt dcMem, 0, 0, w, ht, dcEcran, r.Left, r.Top, w * CAPTURA_PAS, ht * CAPTURA_PAS, SRCCOPY Or CAPTUREBLT
    SelectObject dcMem, vechi

    ReDim pixeli(0 To w * ht - 1)
    With bi.bmiHeader
        .biSize = 40
        .biWidth = w
        .biHeight = -ht
        .biPlanes = 1
        .biBitCount = 32
        .biCompression = 0
    End With
    Captura = (GetDIBits(dcMem, bmp, 0, ht, pixeli(0), bi, 0) = ht)

    DeleteObject bmp
    DeleteDC dcMem
    ReleaseDC 0, dcEcran
    latime = w
    inaltime = ht
End Function

' ---------------------------------------------------------------------
'  Pentru Inregistrare (invata sistem nou): aceeasi copie a ferestrei si
'  aceeasi comparatie ca la ASTEAPTA_SCHIMBARE.
' ---------------------------------------------------------------------
Public Function CopieFereastra(ByVal h As LongPtr, ByRef pixeli() As Long, ByRef latime As Long, ByRef inaltime As Long) As Boolean
    CopieFereastra = Captura(h, pixeli, latime, inaltime)
End Function

Public Function PuncteSchimbate(ByRef a() As Long, ByVal wa As Long, ByVal ha As Long, _
                                ByRef b() As Long, ByVal wb As Long, ByVal hb As Long) As Long
    PuncteSchimbate = Diferente(a, wa, ha, b, wb, hb, FARA_LIMITA)
End Function

Public Function ClepsidraPeFereastra(ByVal h As LongPtr) As Boolean
    ClepsidraPeFereastra = (StareCursor(h) = CURSOR_OCUPAT)
End Function

Public Function PragSchimbare() As Long
    PragSchimbare = PRAG_SCHIMBARE
End Function

' Puncte de captura -> pixeli reali, ca text pentru Log.
' v4.12: pixelii schimbati la ultima AsteaptaSchimbare, in aceleasi unitati ca in Log ("schimbare 49552 px");
' -1 = nemasurat (alta fereastra in fata, fara copia ecranului de dinainte de tasta, ecranul necitit).
Public Function UltimaSchimbarePx() As Long
    UltimaSchimbarePx = mUltimaSchimbarePx
End Function

Private Function PixeliNumar(ByVal puncte As Long) As Long
    If puncte >= FARA_LIMITA \ (CAPTURA_PAS * CAPTURA_PAS) Then
        PixeliNumar = FARA_LIMITA
    Else
        PixeliNumar = puncte * CAPTURA_PAS * CAPTURA_PAS
    End If
End Function

Private Function Pixeli(ByVal puncte As Long) As String
    If puncte >= FARA_LIMITA Then
        Pixeli = "toata fereastra (si-a schimbat marimea)"
    Else
        Pixeli = Format$(CDbl(puncte) * CAPTURA_PAS * CAPTURA_PAS, "0") & " px"
    End If
End Function

' Cate puncte difera (se opreste la "limita", ca sa fie rapid).
Private Function Diferente(ByRef a() As Long, ByVal wa As Long, ByVal ha As Long, _
                           ByRef b() As Long, ByVal wb As Long, ByVal hb As Long, ByVal limita As Long) As Long
    Dim i As Long, n As Long, ultim As Long

    If wa <> wb Or ha <> hb Then
        Diferente = limita              ' fereastra si-a schimbat marimea
        Exit Function
    End If
    ultim = wa * ha - 1
    For i = 0 To ultim
        If a(i) <> b(i) Then
            n = n + 1
            If n >= limita Then Exit For
        End If
    Next i
    Diferente = n
End Function

' Adevarat daca mouse-ul e deasupra ferestrei si arata clepsidra (SAP lucreaza).
' CURSOR_NECUNOSCUT (mouse-ul nu e deasupra ferestrei), CURSOR_LIBER sau CURSOR_OCUPAT (clepsidra).
Private Function StareCursor(ByVal h As LongPtr) As Long
    Dim ci As CURSORINFOAPI
    Dim r As RECTAPI

    StareCursor = CURSOR_NECUNOSCUT
    ci.cbSize = LenB(ci)
    If GetCursorInfo(ci) = 0 Then Exit Function
    If (ci.flags And 1) = 0 Then Exit Function
    If GetWindowRect(h, r) = 0 Then Exit Function
    If ci.ptScreenPos.x < r.Left Or ci.ptScreenPos.x >= r.Right Then Exit Function
    If ci.ptScreenPos.y < r.Top Or ci.ptScreenPos.y >= r.Bottom Then Exit Function
    If mCursorAsteptare = 0 Then
        mCursorAsteptare = LoadCursorW(0, IDC_WAIT)
        mCursorPornire = LoadCursorW(0, IDC_APPSTARTING)
    End If
    If ci.hCursor = mCursorAsteptare Or ci.hCursor = mCursorPornire Then
        StareCursor = CURSOR_OCUPAT
    Else
        StareCursor = CURSOR_LIBER
    End If
End Function

' Asezarea dupa ce a aparut fereastra asteptata: cel mult "maxMs" (PauzaPasMs).
' Mai devreme doar cand robotul VEDE ca SAP e liber: mouse-ul e deasupra ferestrei,
' nu arata clepsidra si ecranul a stat nemiscat LinisteEcranMs. Altfel, PauzaPasMs intreaga.
' Popup-urile (fereastraMica): un popup a aparut = SAP a terminat cererea si asteapta
' raspuns; ajunge sa stea nemiscat LinisteEcranMs, fara sa vad mouse-ul deasupra lui.
' v3.98 (RitmSap): cat firul SAP lucreaza pe procesor (SapRitm.Ocupat), ecranul nu e asezat, chiar
' daca inca nu s-a redesenat (pe baterie SAP poate lucra la literele de dinainte cu ecranul nemiscat).
' Iar cu mouse-ul in alta parte, dupa taste care n-au mers la server (TAB, text), procesorul
' linistit tine locul clepsidrei: "SAP liber, procesor", fara toata PauzaPasMs.
Private Sub AsteaptaAsezare(ByVal h As LongPtr, ByVal maxMs As Long, ByVal fixa As Boolean, _
                            Optional ByVal fereastraMica As Boolean = False)
    Dim curent() As Long, anterior() As Long
    Dim wC As Long, hC As Long, wA As Long, hA As Long
    Dim t0 As Double, acum As Double, tLiniste As Double
    Dim linisteMs As Long, sc As Long
    Dim maxLucru As Double
    Dim cuProcesor As Boolean, faraMouse As Boolean, serverGata As Boolean

    t0 = Cronometru()
    mUltimaAsezare = 0
    mUltimaAsezareCum = ""
    SapServer.Esantion
    If maxMs <= 0 Then Exit Sub

    linisteMs = CLng(Val(Setari.CfgOptional("LinisteEcranMs", "300")))
    If fixa Or linisteMs <= 0 Or linisteMs >= maxMs Or Not Setari.CfgBoolOptional("AsteptareInteligenta", True) Then
        AsteaptaMs maxMs
        mUltimaAsezare = Cronometru() - t0
        mUltimaAsezareCum = IIf(fixa, "PauzaPasMs intreaga: pasul creeaza documente", "PauzaPasMs")
        Exit Sub
    End If
    acum = Cronometru()
    If Not Captura(h, anterior, wA, hA) Then
        AsteaptaMs maxMs
        mUltimaAsezare = Cronometru() - t0
        mUltimaAsezareCum = "PauzaPasMs"
        Exit Sub
    End If

    maxLucru = Cronometru() - acum         ' prima copie a ecranului
    tLiniste = t0
    mUltimaAsezareCum = "PauzaPasMs"
    ' v3.98: procesorul firului SAP; fara mouse pe SAP ajunge doar dupa taste fara server
    cuProcesor = SapRitm.CuProcesor()
    If cuProcesor Then Call SapRitm.Ocupat(h)              ' punctul de plecare al masurarii
    faraMouse = cuProcesor And Tastatura.UltimeleTasteLocale()
    ' v4.00: dupa taste locale (TAB, text) SAP n-a fost la server: ajunge o liniste scurta, cu procesorul SAP linistit
    If faraMouse Then linisteMs = RitmLogica.LinisteEcranLocal(linisteMs, CLng(Val(Setari.CfgOptional("LinisteEcranLocalMs", "100"))))
    Do
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 50
        acum = Cronometru()
        If (acum - t0) * 1000# >= maxMs Then Exit Do
        If Not InFata(h) Then Exit Do                     ' apelantul verifica din nou fereastra
        If Not Captura(h, curent, wC, hC) Then
            AsteaptaMs maxMs - (acum - t0) * 1000#
            Exit Do
        End If
        sc = StareCursor(h)
        If cuProcesor Then
            If SapRitm.Ocupat(h) Then tLiniste = acum      ' SAP lucreaza (poate fara sa fi redesenat)
        End If
        ' v4.03 (Config ServerContoare = DA): serverul a raspuns dupa ENTER / F-uri si I/O e linistit
        serverGata = False
        If cuProcesor And Not faraMouse And sc = CURSOR_NECUNOSCUT Then serverGata = SapServer.RaspunsGata(linisteMs)
        If Not fereastraMica And sc = CURSOR_OCUPAT Then
            tLiniste = acum                 ' clepsidra
        ElseIf Not fereastraMica And sc = CURSOR_NECUNOSCUT And Not faraMouse And Not serverGata Then
            tLiniste = acum                 ' mouse-ul nu e pe SAP: nu pot confirma (fara raspunsul serverului)
        ElseIf Diferente(curent, wC, hC, anterior, wA, hA, PRAG_LINISTE) >= PRAG_LINISTE Then
            tLiniste = acum
        ElseIf (acum - tLiniste) * 1000# >= linisteMs Then
            If fereastraMica Then
                mUltimaAsezareCum = "popup nemiscat"
            ElseIf sc = CURSOR_NECUNOSCUT And Not faraMouse Then
                mUltimaAsezareCum = "SAP liber, server (I/O)"
            ElseIf sc = CURSOR_NECUNOSCUT Then
                mUltimaAsezareCum = "SAP liber, procesor"
            Else
                mUltimaAsezareCum = "SAP liber"
            End If
            If faraMouse Then mUltimaAsezareCum = mUltimaAsezareCum & ", dupa taste locale"
            Exit Do
        End If
        anterior = curent
        wA = wC
        hA = hC
        If Cronometru() - acum > maxLucru Then maxLucru = Cronometru() - acum
    Loop
    mUltimaAsezare = Cronometru() - t0
    Jurnal.NotaLenta "captura + comparare ecran la asezare (cea mai lunga)", maxLucru
End Sub

' Pentru Log: cat a durat asezarea ultimului ecran si de ce.
Public Function DescriereAsezare() As String
    Dim s As String

    s = DescriereGasire()
    If Len(mUltimaAsezareCum) > 0 Then
        If Len(s) > 0 Then s = s & "; "
        s = s & "ecran asezat in " & Format$(mUltimaAsezare, "0.0") & " s (" & mUltimaAsezareCum & ")"
    End If
    s = CuServer(s)
    DescriereAsezare = s
End Function

' Pentru Log: daca fereastra pasului n-a fost imediat in fata, dupa cat a ajuns
' acolo si ce era in fata pana atunci (de ex. SAP inca pe ecranul de dinainte).
Public Function DescriereGasire() As String
    If mUltimaGasire < 0.5 Then Exit Function
    DescriereGasire = "fereastra pasului in fata dupa " & Format$(mUltimaGasire, "0.0") & " s" & _
                      IIf(Len(mUltimaAltaFereastra) > 0, " (pana atunci in fata: " & mUltimaAltaFereastra & ")", "")
End Function

' v4.03: textul pentru Log, cu randul serverului (contoarele I/O ale SAP Logon dupa ultima tasta catre server).
Private Function CuServer(ByVal s As String) As String
    Dim srv As String

    srv = SapServer.Descriere()
    If Len(srv) = 0 Then
        CuServer = s
    ElseIf Len(s) = 0 Then
        CuServer = srv
    Else
        CuServer = s & "; " & srv
    End If
End Function

Private Sub AsteaptaMs(ByVal ms As Double)
    Dim t0 As Double

    t0 = Cronometru()
    Do While (Cronometru() - t0) * 1000# < ms
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 50
    Loop
End Sub
