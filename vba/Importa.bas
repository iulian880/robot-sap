Attribute VB_Name = "Importa"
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
'  Importa - preia datele dintr-o versiune mai veche a robotului, ca sa
'  nu refaci nimic dupa o actualizare:
'    - setarile din Config (Comun si coloanele sistemelor),
'    - pasii (optional: poti pastra pasii versiunii noi),
'    - Log-ul si Rezultatele,
'    - formularele invatate (foaia Sabloane).
'  Timpii (sectiunea TIMPI DE ASTEPTARE) se pot pastra pe cei noi.
'  Sistemele livrate gata facute cu aceasta versiune (numele ascuns PasiLivrate
'  din registru, de ex. PT) isi pastreaza pasii noi, iar formularele legate
'  de un sistem fara pasi din formular ({F:...}) se leaga de sistemul livrat.
'  Sistemele scoase din aceasta versiune (SISTEME_SCOASE, de ex. R3) nu se
'  mai aduc din fisierul vechi.
'  Blocul Tichet (Process tickets mode) e acelasi la toate sistemele: pasii
'  vechi, fara el, il primesc in fata (ScriePasi).
'  Sistemele redenumite in v3.10 (S4HANA -> S4, R3_PPT -> PT) se aduc cu numele
'  nou: coloanele din Config, SistemActiv, foile Pasi_, coloana Sistem din
'  Sabloane, Log si Rezultate (SISTEME_REDENUMITE).
'  Fisierul vechi se deschide doar pentru citire, fara macro-uri.
'  Merge si cu formatul v2 (Config / Pasi / Log / Rezultate pe randul 1).
' =====================================================================

' Chei care NU se iau din fisierul vechi, pentru ca valoarea lor implicita
' s-a schimbat: TextPrinTaste a fost DA in v3.3, NU in v3.4-v3.4.3 si e DA
' de la v3.4.4 (textele tastate, tranzactiile din caseta tot cu Ctrl+V).
Private Const CHEI_NEIMPORTATE As String = ";TextPrinTaste;"

Private mPastrati As String         ' sistemele livrate ai caror pasi noi au ramas (pentru mesaj)

' Sisteme scoase din aceasta versiune: nu se mai creeaza din fisierul vechi (nici coloana
' din Config, nici foaia Pasi_). R3 era doar copia pasilor S4HANA (acum S4), "de confirmat";
' sistemul R3 real este PT (fost R3_PPT), livrat cu pasii lui.
Private Const SISTEME_SCOASE As String = ";R3;"
Private mScoase As String           ' sistemele scoase gasite in fisierul vechi (pentru mesaj)

' Sisteme redenumite in v3.10: numele vechi = numele nou.
Private Const SISTEME_REDENUMITE As String = ";S4HANA=S4;R3_PPT=PT;"
Private mRedenumite As String       ' redenumirile gasite in fisierul vechi (pentru mesaj)

' Chei redenumite in Config (v3.57): cheia veche = cheia noua (valorile migreaza automat la import).
Private Const CHEI_REDENUMITE As String = ";DosarSpares=Dosar3rdPartyHCGB;DosarShareSpares=DosarShare3rdPartyHCGB;"

' Chei cu liste de nume ("a; b") care la import se unesc cu valoarea presetata in versiunea noua, ca sa nu se piarda
' un nume adaugat aici (v3.83: AprobareInternalUser; v3.78-v3.82 aveau doar primul nume).
Private Const CHEI_LISTA_UNITA As String = ";AprobareInternalUser;"

Public Sub ImportaDinVersiuneaVeche()
    Dim cale As String
    Dim raspPasi As VbMsgBoxResult, raspTimpi As VbMsgBoxResult
    Dim wbV As Workbook
    Dim deschisDeMine As Boolean
    Dim securitate As Long
    Dim nCfg As Long, nPasi As Long, nLog As Long, nRez As Long, nPastrati As Long, nSab As Long
    Dim descr As String, legate As String, sabLivrate As String
    Dim livrate As Variant

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza. Opreste-l intai.", vbExclamation, "Robot SAP"
        Exit Sub
    End If

    cale = AlegeFisierVechi()
    If Len(cale) = 0 Then Exit Sub
    If StrComp(cale, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "Ai ales chiar acest fisier. Alege versiunea veche a robotului.", vbExclamation, "Robot SAP"
        Exit Sub
    End If

    raspPasi = MsgBox("Import si PASII din fisierul vechi?" & vbCrLf & vbCrLf & _
                      "Da = pasii tai vechi inlocuiesc pasii din aceasta versiune." & vbCrLf & _
                      "Nu = pastrez pasii din aceasta versiune (cand versiunea noua aduce pasi imbunatatiti).", _
                      vbYesNoCancel + vbQuestion + vbDefaultButton2, "Robot SAP - import")
    If raspPasi = vbCancel Then Exit Sub
    raspTimpi = MsgBox("Import si TIMPII (sectiunea TIMPI DE ASTEPTARE din Config)?" & vbCrLf & vbCrLf & _
                       "Da = timpii tai vechi." & vbCrLf & _
                       "Nu = pastrez timpii din aceasta versiune (cand versiunea noua aduce timpi mai buni).", _
                       vbYesNoCancel + vbQuestion + vbDefaultButton2, "Robot SAP - import")
    If raspTimpi = vbCancel Then Exit Sub

    On Error GoTo Eroare
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wbV = RegistruDeschis(cale)
    If wbV Is Nothing Then
        securitate = Application.AutomationSecurity
        Application.AutomationSecurity = 3              ' fara macro-uri in fisierul vechi
        Set wbV = Application.Workbooks.Open(cale, UpdateLinks:=0, ReadOnly:=True)
        Application.AutomationSecurity = securitate
        securitate = 0
        deschisDeMine = True
    End If

    mPastrati = ""
    mScoase = ""
    mRedenumite = ""
    nCfg = ImportaConfig(wbV, (raspTimpi = vbYes), nPastrati)
    If raspPasi = vbYes Then nPasi = ImportaPasi(wbV)
    nLog = ImportaRanduri(wbV, Foi.FOAIE_LOG, Foi.RAND_CAP_LOG, Foi.L_NR_COL)
    RedenumesteInColoana Foi.FOAIE_LOG, Foi.RAND_CAP_LOG, Foi.L_SISTEM
    nRez = ImportaRanduri(wbV, Foi.FOAIE_REZ, Foi.RAND_CAP_REZ, Foi.R_NR_COL)
    RedenumesteInColoana Foi.FOAIE_REZ, Foi.RAND_CAP_REZ, Foi.R_SISTEM
    If Not FoaieDin(wbV, Sabloane.FOAIE_SABLOANE) Is Nothing Then
        Sabloane.AsiguraFoaie
        livrate = RanduriSabloane()             ' formularele livrate cu aceasta versiune (de ex. PPT)
        nSab = ImportaRanduri(wbV, Sabloane.FOAIE_SABLOANE, Sabloane.RAND_CAP_SAB, Sabloane.SB_NR_COL)
        RedenumesteInColoana Sabloane.FOAIE_SABLOANE, Sabloane.RAND_CAP_SAB, Sabloane.SB_SISTEM
        sabLivrate = PuneSabloaneLivrateIntai(livrate)
        legate = LeagaFormulareDeSistemulLivrat()
    End If

    If deschisDeMine Then wbV.Close SaveChanges:=False
    Application.EnableEvents = True
    Setari.InvalideazaCache
    Foi.ActualizeazaRezumatSigur
    Interfata.ActualizeazaSigur
    ThisWorkbook.Worksheets(Interfata.FOAIE_PANOU).Activate
    Application.ScreenUpdating = True

    MsgBox "Import terminat din:" & vbCrLf & cale & vbCrLf & vbCrLf & _
           "Setari copiate: " & nCfg & IIf(nPastrati > 0, "  (" & nPastrati & " timpi pastrati din versiunea noua)", "") & vbCrLf & _
           "Pasi: " & IIf(raspPasi = vbYes, nPasi & " foi de pasi copiate", "pastrati din versiunea noua") & vbCrLf & _
           IIf(Len(mPastrati) > 0, "Pasii noi pentru " & mPastrati & " (vin cu aceasta versiune) au ramas; cei vechi nu i-am copiat." & vbCrLf, "") & _
           IIf(Len(mScoase) > 0, "Sistemul " & mScoase & " nu mai exista in aceasta versiune: nu l-am copiat." & vbCrLf, "") & _
           IIf(Len(mRedenumite) > 0, "Sisteme redenumite: " & mRedenumite & " (setarile, pasii si formularele lor au venit cu numele nou)." & vbCrLf, "") & _
           IIf(Len(legate) > 0, legate & vbCrLf, "") & _
           "Randuri Log: " & nLog & vbCrLf & _
           "Randuri Rezultate: " & nRez & vbCrLf & _
           IIf(nSab > 0, "Formulare (Sabloane): " & nSab & " randuri" & vbCrLf, "") & _
           IIf(Len(sabLivrate) > 0, "Formularul livrat " & sabLivrate & " ramane primul: merge cu pasii livrati." & vbCrLf, "") & vbCrLf & _
           "Salveaza fisierul (Ctrl+S).", vbInformation, "Robot SAP"
    Exit Sub

Eroare:
    descr = Err.Description
    On Error Resume Next
    If securitate <> 0 Then Application.AutomationSecurity = securitate
    If deschisDeMine Then wbV.Close SaveChanges:=False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Importul s-a oprit: " & descr, vbExclamation, "Robot SAP"
End Sub

' ---------------------------------------------------------------------
'  Config
' ---------------------------------------------------------------------
Private Function ImportaConfig(ByVal wbV As Workbook, ByVal cuTimpi As Boolean, ByRef nPastrati As Long) As Long
    Dim wsV As Worksheet, ws As Worksheet
    Dim vechi As Object, timpi As Object, d As Object
    Dim profileVechi As New Collection
    Dim it As Variant, p As Variant
    Dim r As Long, c As Long, ultim As Long, cExpV As Long, cExp As Long
    Dim k As String, kBrut As String, cap As String

    Set wsV = FoaieDin(wbV, Setari.FOAIE_CONFIG)
    If wsV Is Nothing Then Exit Function

    Set vechi = CreateObject("Scripting.Dictionary")
    vechi.CompareMode = vbTextCompare

    If StrComp(CStr(wsV.Cells(1, 1).Value), "Cheie", vbTextCompare) = 0 Then
        ' v2: Cheie | Valoare | Explicatie, pe randul 1
        ultim = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
        For r = 2 To ultim
            kBrut = Trim$(CStr(wsV.Cells(r, 1).Value))
            k = CheieNoua(kBrut)
            If Len(k) > 0 Then
                If StrComp(kBrut, k, vbTextCompare) = 0 Or Not vechi.Exists(k) Then
                    vechi(k) = Array(ValoareCheie(k, Trim$(CStr(wsV.Cells(r, 2).Value))), Nothing)
                End If
            End If
        Next r
    Else
        ' v3: Cheie | Comun | sisteme ... | Explicatie, pe randul RAND_CAP_CONFIG
        cExpV = ColoanaCap(wsV, Setari.RAND_CAP_CONFIG, "Explicatie")
        If cExpV = 0 Then Exit Function
        For c = Setari.COL_COMUN + 1 To cExpV - 1
            cap = NumeNou(Trim$(CStr(wsV.Cells(Setari.RAND_CAP_CONFIG, c).Value)))
            If Len(cap) > 0 Then profileVechi.Add cap
        Next c
        ultim = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
        For r = Setari.RAND_CAP_CONFIG + 1 To ultim
            kBrut = Trim$(CStr(wsV.Cells(r, 1).Value))
            k = CheieNoua(kBrut)
            If Len(k) > 0 And InStr(k, " ") = 0 And Not Setari.EsteRandSectiune(k) Then
                If StrComp(kBrut, k, vbTextCompare) = 0 Or Not vechi.Exists(k) Then
                    Set d = CreateObject("Scripting.Dictionary")
                    d.CompareMode = vbTextCompare
                    For c = Setari.COL_COMUN + 1 To cExpV - 1
                        cap = NumeNou(Trim$(CStr(wsV.Cells(Setari.RAND_CAP_CONFIG, c).Value)))
                        If Len(cap) > 0 Then d(cap) = ValoareCheie(k, Trim$(CStr(wsV.Cells(r, c).Value)))
                    Next c
                    vechi(k) = Array(ValoareCheie(k, Trim$(CStr(wsV.Cells(r, Setari.COL_COMUN).Value))), d)
                End If
            End If
        Next r
    End If

    ' sistemele care exista doar in fisierul vechi
    Set ws = ThisWorkbook.Worksheets(Setari.FOAIE_CONFIG)
    For Each p In profileVechi
        If Setari.ColoanaProfil(ws, CStr(p)) = 0 Then
            If SistemScos(CStr(p)) Then
                NoteazaScos CStr(p)
            Else
                Setari.ProfilNou CStr(p), PrimulProfil()
                If Foi.FoaieDupaNume(Setari.NumeFoaiePasi(CStr(p))) Is Nothing Then
                    EditorPasi.CopiazaPentruProfil PrimulProfil(), CStr(p)
                End If
            End If
        End If
    Next p

    ' cheile din sectiunea TIMPI DE ASTEPTARE
    Set timpi = CreateObject("Scripting.Dictionary")
    timpi.CompareMode = vbTextCompare
    For Each it In Setari.Catalog()
        If it(0) = Setari.S_TIMPI Then timpi(it(1)) = True
    Next it

    cExp = Setari.ColoanaExplicatie(ws)
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = Setari.RAND_CAP_CONFIG + 1 To ultim
        k = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(k) > 0 And vechi.Exists(k) And InStr(1, CHEI_NEIMPORTATE, ";" & k & ";", vbTextCompare) = 0 Then
            it = vechi(k)
            If Not cuTimpi And timpi.Exists(k) Then
                nPastrati = nPastrati + 1
            ElseIf StrComp(k, "SistemActiv", vbTextCompare) = 0 And Setari.ColoanaProfil(ws, CStr(it(0))) = 0 Then
                ' sistemul activ din fisierul vechi nu exista aici (de ex. R3, scos): ramane cel de acum
            Else
                ws.Cells(r, Setari.COL_COMUN).Value = ValoareImportata(k, it(0), ws.Cells(r, Setari.COL_COMUN).Value)
                If IsObject(it(1)) Then
                    If Not it(1) Is Nothing Then
                        Set d = it(1)
                        For c = Setari.COL_COMUN + 1 To cExp - 1
                            cap = Trim$(CStr(ws.Cells(Setari.RAND_CAP_CONFIG, c).Value))
                            If d.Exists(cap) Then ws.Cells(r, c).Value = ValoareImportata(k, d(cap), ws.Cells(r, c).Value)
                        Next c
                    End If
                End If
                ImportaConfig = ImportaConfig + 1
            End If
        End If
    Next r
End Function

' ---------------------------------------------------------------------
'  Pasi
' ---------------------------------------------------------------------
Private Function ImportaPasi(ByVal wbV As Workbook) As Long
    Dim wsV As Worksheet
    Dim v As Variant
    Dim livrate As String, profil As String

    Dim livrat As Boolean

    livrate = PasiLivrate()
    For Each wsV In wbV.Worksheets
        ' sistemele redenumite (Pasi_S4HANA -> Pasi_S4, Pasi_R3_PPT -> Pasi_PT)
        profil = Mid$(wsV.Name, Len(Setari.PREFIX_PASI) + 1)
        If wsV.Name Like Setari.PREFIX_PASI & "*" Then profil = NumeNou(profil)
        livrat = False
        If wsV.Name Like Setari.PREFIX_PASI & "*" And InStr(1, livrate, ";" & profil & ";", vbTextCompare) > 0 Then
            livrat = Not (Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil)) Is Nothing)
        End If
        If livrat Then
            ' pasii rescrisi, livrati cu aceasta versiune, raman
            mPastrati = mPastrati & IIf(Len(mPastrati) > 0, ", ", "") & profil
        ElseIf wsV.Name Like Setari.PREFIX_PASI & "*" And SistemScos(profil) And Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil)) Is Nothing Then
            ' sistem scos din aceasta versiune: pasii lui nu se mai aduc
            NoteazaScos profil
        ElseIf wsV.Name Like Setari.PREFIX_PASI & "*" And wsV.ListObjects.Count > 0 Then
            If Not wsV.ListObjects(1).DataBodyRange Is Nothing Then
                v = wsV.ListObjects(1).DataBodyRange.Resize(, EditorPasi.NR_COL_PASI).Value
                ScriePasi profil, v
                ImportaPasi = ImportaPasi + 1
            End If
        ElseIf wsV.Name = "Pasi" Then
            v = PasiV2(wsV)
            If Not IsEmpty(v) Then
                ScriePasi PrimulProfil(), v
                ImportaPasi = ImportaPasi + 1
            End If
        End If
    Next wsV
End Function

' Numele nou al unui sistem redenumit in v3.10 (S4HANA -> S4, R3_PPT -> PT); altfel acelasi.
Private Function NumeNou(ByVal profil As String) As String
    Dim p As Long, q As Long
    Dim vechi As String, nou As String

    vechi = Trim$(profil)
    NumeNou = vechi
    If Len(vechi) = 0 Then Exit Function
    p = InStr(1, SISTEME_REDENUMITE, ";" & vechi & "=", vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(vechi) + 2
    q = InStr(p, SISTEME_REDENUMITE, ";")
    nou = Mid$(SISTEME_REDENUMITE, p, q - p)
    NumeNou = nou
    If InStr(1, ", " & mRedenumite & ", ", ", " & vechi & " -> " & nou & ", ", vbTextCompare) = 0 Then
        mRedenumite = mRedenumite & IIf(Len(mRedenumite) > 0, ", ", "") & vechi & " -> " & nou
    End If
End Function

' Numele nou al unei chei redenumite din Config (v3.57: DosarSpares -> Dosar3rdPartyHCGB); altfel aceeasi.
Private Function CheieNoua(ByVal cheie As String) As String
    Dim p As Long, q As Long
    Dim vechi As String

    vechi = Trim$(cheie)
    CheieNoua = vechi
    If Len(vechi) = 0 Then Exit Function
    p = InStr(1, CHEI_REDENUMITE, ";" & vechi & "=", vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(vechi) + 2
    q = InStr(p, CHEI_REDENUMITE, ";")
    If q > p Then CheieNoua = Mid$(CHEI_REDENUMITE, p, q - p)
End Function

' Valoarea unei chei din Config-ul vechi: SistemActiv cu numele nou al sistemului.
Private Function ValoareCheie(ByVal cheie As String, ByVal valoare As String) As String
    If StrComp(cheie, "SistemActiv", vbTextCompare) = 0 Then ValoareCheie = NumeNou(valoare) Else ValoareCheie = valoare
End Function

' v3.83: valoarea scrisa in Config la import: cea veche; la cheile din CHEI_LISTA_UNITA, lista veche unita cu cea
' presetata in versiunea noua (BrowserLogica.UnesteListaNume: ordinea pastrata, fara dubluri).
Private Function ValoareImportata(ByVal cheie As String, ByVal valVeche As Variant, ByVal valNoua As Variant) As String
    ValoareImportata = CStr(valVeche)
    If InStr(1, CHEI_LISTA_UNITA, ";" & cheie & ";", vbTextCompare) = 0 Then Exit Function
    If IsError(valNoua) Then Exit Function
    ValoareImportata = BrowserLogica.UnesteListaNume(CStr(valVeche), CStr(valNoua))
End Function

' Numele vechi de sisteme din randurile importate (coloana Sistem) devin cele noi.
Private Sub RedenumesteInColoana(ByVal numeFoaie As String, ByVal randCap As Long, ByVal col As Long)
    Dim ws As Worksheet
    Dim v As Variant
    Dim ultim As Long, r As Long
    Dim nou As String
    Dim schimbat As Boolean

    Set ws = Foi.FoaieDupaNume(numeFoaie)
    If ws Is Nothing Then Exit Sub
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim <= randCap Then Exit Sub
    If ultim = randCap + 1 Then
        If IsError(ws.Cells(ultim, col).Value) Then Exit Sub
        nou = NumeNou(CStr(ws.Cells(ultim, col).Value))
        If StrComp(nou, CStr(ws.Cells(ultim, col).Value), vbBinaryCompare) <> 0 Then ws.Cells(ultim, col).Value = nou
        Exit Sub
    End If
    v = ws.Range(ws.Cells(randCap + 1, col), ws.Cells(ultim, col)).Value
    For r = 1 To UBound(v, 1)
        If Not IsError(v(r, 1)) Then
            nou = NumeNou(CStr(v(r, 1)))
            If StrComp(nou, CStr(v(r, 1)), vbBinaryCompare) <> 0 Then
                v(r, 1) = nou
                schimbat = True
            End If
        End If
    Next r
    If schimbat Then ws.Range(ws.Cells(randCap + 1, col), ws.Cells(ultim, col)).Value = v
End Sub

Private Function SistemScos(ByVal profil As String) As Boolean
    SistemScos = (Len(Trim$(profil)) > 0 And InStr(1, SISTEME_SCOASE, ";" & Trim$(profil) & ";", vbTextCompare) > 0)
End Function

Private Sub NoteazaScos(ByVal profil As String)
    If InStr(1, ", " & mScoase & ", ", ", " & profil & ", ", vbTextCompare) = 0 Then
        mScoase = mScoase & IIf(Len(mScoase) > 0, ", ", "") & profil
    End If
End Sub

' Sistemele livrate gata facute (numele ascuns PasiLivrate, de ex. "PT"), ca ";PT;".
Private Function PasiLivrate() As String
    Dim s As String

    On Error Resume Next
    s = CStr(ThisWorkbook.Names("PasiLivrate").RefersTo)
    On Error GoTo 0
    s = Trim$(Replace(Replace(s, "=", ""), Chr$(34), ""))
    If Len(s) > 0 Then PasiLivrate = ";" & s & ";"
End Function

' Pasii sistemului scriu macar o valoare din formular ({F:...})?
Private Function PasiCuFormular(ByVal profil As String) As Boolean
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long

    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Exit Function
    If ws.ListObjects.Count = 0 Then Exit Function
    If ws.ListObjects(1).DataBodyRange Is Nothing Then Exit Function
    v = ws.ListObjects(1).ListColumns(EditorPasi.P_VAL).DataBodyRange.Value
    If Not IsArray(v) Then
        PasiCuFormular = (InStr(CStr(v), "{F:") > 0)
        Exit Function
    End If
    For r = 1 To UBound(v, 1)
        If InStr(CStr(v(r, 1)), "{F:") > 0 Then
            PasiCuFormular = True
            Exit Function
        End If
    Next r
End Function

' Randurile foii Sabloane de acum (formularele livrate cu aceasta versiune), inainte de import.
Private Function RanduriSabloane() As Variant
    Dim ws As Worksheet
    Dim ultim As Long

    Set ws = Foi.FoaieDupaNume(Sabloane.FOAIE_SABLOANE)
    If ws Is Nothing Then Exit Function
    ultim = ws.Cells(ws.Rows.Count, Sabloane.SB_SABLON).End(xlUp).Row
    If ultim <= Sabloane.RAND_CAP_SAB + 1 Then Exit Function
    RanduriSabloane = ws.Range(ws.Cells(Sabloane.RAND_CAP_SAB + 1, 1), ws.Cells(ultim, Sabloane.SB_NR_COL)).Value
End Function

' Formularele livrate (de ex. PPT, cu pasii PT livrati) vin primele in foaia Sabloane, dupa import:
' recunoasterea ia primul formular care se potriveste, iar pasii livrati folosesc numele campurilor
' din definitia livrata. Un formular din fisierul vechi cu acelasi nume e inlocuit; celelalte raman,
' dupa. Intoarce numele formularelor livrate (pentru mesaj).
Private Function PuneSabloaneLivrateIntai(ByVal livrate As Variant) As String
    Dim ws As Worksheet
    Dim imp As Variant
    Dim rez() As Variant
    Dim nume As String, lista As String
    Dim ultim As Long, nL As Long, nI As Long, n As Long, r As Long, c As Long, k As Long

    If Not IsArray(livrate) Then Exit Function
    Set ws = Foi.FoaieDupaNume(Sabloane.FOAIE_SABLOANE)
    If ws Is Nothing Then Exit Function
    nL = UBound(livrate, 1)
    For r = 1 To nL
        If UCase$(Trim$(CStr(livrate(r, Sabloane.SB_TIP)))) = Sabloane.TIP_SABLON Then
            nume = Trim$(CStr(livrate(r, Sabloane.SB_SABLON)))
            If Len(nume) > 0 Then lista = lista & ";" & UCase$(nume) & ";"
        End If
    Next r
    If Len(lista) = 0 Then Exit Function

    ultim = ws.Cells(ws.Rows.Count, Sabloane.SB_SABLON).End(xlUp).Row
    If ultim > Sabloane.RAND_CAP_SAB Then
        imp = ws.Range(ws.Cells(Sabloane.RAND_CAP_SAB + 1, 1), ws.Cells(ultim, Sabloane.SB_NR_COL)).Value
        If IsArray(imp) Then nI = UBound(imp, 1)
    End If
    n = nL
    For r = 1 To nI
        If InStr(1, lista, ";" & UCase$(Trim$(CStr(imp(r, Sabloane.SB_SABLON)))) & ";", vbBinaryCompare) = 0 Then n = n + 1
    Next r
    ReDim rez(1 To n, 1 To Sabloane.SB_NR_COL)
    For r = 1 To nL
        k = k + 1
        For c = 1 To Sabloane.SB_NR_COL
            rez(k, c) = CStr(livrate(r, c))
        Next c
    Next r
    For r = 1 To nI
        If InStr(1, lista, ";" & UCase$(Trim$(CStr(imp(r, Sabloane.SB_SABLON)))) & ";", vbBinaryCompare) = 0 Then
            k = k + 1
            For c = 1 To Sabloane.SB_NR_COL
                rez(k, c) = CStr(imp(r, c))
            Next c
        End If
    Next r
    If ultim > Sabloane.RAND_CAP_SAB Then ws.Range(ws.Cells(Sabloane.RAND_CAP_SAB + 1, 1), ws.Cells(ultim, Sabloane.SB_NR_COL)).ClearContents
    ws.Range(ws.Cells(Sabloane.RAND_CAP_SAB + 1, 1), ws.Cells(Sabloane.RAND_CAP_SAB + n, Sabloane.SB_NR_COL)).NumberFormat = "@"
    ws.Cells(Sabloane.RAND_CAP_SAB + 1, 1).Resize(n, Sabloane.SB_NR_COL).Value = rez
    PuneSabloaneLivrateIntai = Replace(Mid$(lista, 2, Len(lista) - 2), ";;", ", ")
End Function

' Formularele (foaia Sabloane) legate de un sistem care nu exista sau ai carui pasi
' nu scriu nimic din formular nu pot rula. Daca versiunea vine cu un singur sistem
' cu pasi din formular (de ex. PT), le leg de el. Intoarce textul pentru mesaj.
Private Function LeagaFormulareDeSistemulLivrat() As String
    Dim ws As Worksheet
    Dim parti() As String
    Dim livrate As String, tinta As String, sablon As String, sistem As String, legate As String
    Dim i As Long, n As Long, r As Long, ultim As Long

    livrate = PasiLivrate()
    If Len(livrate) <= 2 Then Exit Function
    parti = Split(Mid$(livrate, 2, Len(livrate) - 2), ";")
    For i = LBound(parti) To UBound(parti)
        If Len(Trim$(parti(i))) > 0 Then
            If PasiCuFormular(Trim$(parti(i))) Then
                n = n + 1
                tinta = Trim$(parti(i))
            End If
        End If
    Next i
    If n <> 1 Then Exit Function

    Set ws = Foi.FoaieDupaNume(Sabloane.FOAIE_SABLOANE)
    If ws Is Nothing Then Exit Function
    ultim = ws.Cells(ws.Rows.Count, Sabloane.SB_SABLON).End(xlUp).Row
    For r = Sabloane.RAND_CAP_SAB + 1 To ultim
        If UCase$(Trim$(CStr(ws.Cells(r, Sabloane.SB_TIP).Value))) = Sabloane.TIP_SABLON Then
            sablon = Trim$(CStr(ws.Cells(r, Sabloane.SB_SABLON).Value))
            sistem = Trim$(CStr(ws.Cells(r, Sabloane.SB_SISTEM).Value))
            ' fara sistem (de ex. Spares livrat, v3.46) = inca fara pasi: ramane nelegat, nu trece pe pasii altui formular
            If Len(sablon) > 0 And Len(sistem) > 0 And StrComp(sistem, tinta, vbTextCompare) <> 0 Then
                If Not ProfilExista(sistem) Or Not PasiCuFormular(sistem) Then
                    Sabloane.LeagaSistem sablon, tinta
                    legate = legate & IIf(Len(legate) > 0, ", ", "") & sablon & IIf(Len(sistem) > 0, " (era " & sistem & ")", "")
                End If
            End If
        End If
    Next r
    If Len(legate) > 0 Then LeagaFormulareDeSistemulLivrat = "Formularul " & legate & " ruleaza acum cu pasii " & tinta & "."
End Function

Private Function ProfilExista(ByVal nume As String) As Boolean
    Dim p As Variant

    If Len(nume) = 0 Then Exit Function
    For Each p In Setari.Profile()
        If StrComp(CStr(p), nume, vbTextCompare) = 0 Then
            ProfilExista = True
            Exit Function
        End If
    Next p
End Function

' Scrie pasii (tabloul v, 10 coloane) in foaia sistemului; creeaza sistemul daca lipseste.
' O foloseste si Interpretor (Aplica). Pasii fara blocul Tichet il primesc in fata (CuBlocTichet).
Public Sub ScriePasi(ByVal profil As String, ByRef v As Variant)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim n As Long
    Dim w As Variant

    If Setari.ColoanaProfil(ThisWorkbook.Worksheets(Setari.FOAIE_CONFIG), profil) = 0 Then
        Setari.ProfilNou profil, PrimulProfil()
    End If
    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then
        EditorPasi.CopiazaPentruProfil PrimulProfil(), profil
        Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    End If
    w = CuBlocTichet(v, ws)

    Set lo = EditorPasi.TabelPasi(ws)
    n = UBound(w, 1)
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
    lo.Resize lo.HeaderRowRange.Resize(n + 1)
    lo.ListColumns(EditorPasi.P_VAL).DataBodyRange.NumberFormat = "@"
    lo.DataBodyRange.Value = w
    EditorPasi.FormateazaPasi ws, profil
End Sub

' Blocul Tichet (Process tickets mode) e acelasi la toate sistemele. Pasii fara el (de ex. cei
' importati din versiunea veche, sau un sistem invatat) il primesc in fata, renumerotati: din
' foaia sistemului, inainte de a fi rescrisa, sau de la primul sistem care il are.
Private Function CuBlocTichet(ByRef v As Variant, ByVal ws As Worksheet) As Variant
    Dim bt As Variant, p As Variant
    Dim rez() As Variant
    Dim wsS As Worksheet
    Dim n As Long, nT As Long, i As Long, c As Long

    CuBlocTichet = v
    If Len(EditorPasi.BlocuriTichet(v)) > 0 Then Exit Function
    bt = RanduriTichet(ws)
    If IsEmpty(bt) Then
        For Each p In Setari.Profile()
            Set wsS = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(CStr(p)))
            bt = RanduriTichet(wsS)
            If Not IsEmpty(bt) Then Exit For
        Next p
    End If
    If IsEmpty(bt) Then Exit Function

    nT = UBound(bt, 1)
    n = UBound(v, 1)
    ReDim rez(1 To nT + n, 1 To EditorPasi.NR_COL_PASI)
    For i = 1 To nT
        For c = 1 To EditorPasi.NR_COL_PASI
            rez(i, c) = bt(i, c)
        Next c
    Next i
    For i = 1 To n
        For c = 1 To EditorPasi.NR_COL_PASI
            rez(nT + i, c) = v(i, c)
        Next c
    Next i
    For i = 1 To nT + n
        rez(i, EditorPasi.P_NR) = i
    Next i
    CuBlocTichet = rez
End Function

' Randurile blocului Tichet din foaia de pasi; Empty daca foaia nu-l are.
Private Function RanduriTichet(ByVal ws As Worksheet) As Variant
    Dim v As Variant
    Dim rez() As Variant
    Dim blocuri As String
    Dim r As Long, c As Long, n As Long

    On Error GoTo Gata
    If ws Is Nothing Then Exit Function
    If ws.ListObjects.Count = 0 Then Exit Function
    If ws.ListObjects(1).DataBodyRange Is Nothing Then Exit Function
    v = EditorPasi.CitestePasi(ws)
    blocuri = EditorPasi.BlocuriTichet(v)
    If Len(blocuri) = 0 Then Exit Function
    For r = 1 To UBound(v, 1)
        If EditorPasi.InLista(CStr(v(r, EditorPasi.P_BLOC)), blocuri) Then n = n + 1
    Next r
    ReDim rez(1 To n, 1 To EditorPasi.NR_COL_PASI)
    n = 0
    For r = 1 To UBound(v, 1)
        If EditorPasi.InLista(CStr(v(r, EditorPasi.P_BLOC)), blocuri) Then
            n = n + 1
            For c = 1 To EditorPasi.NR_COL_PASI
                rez(n, c) = v(r, c)
            Next c
        End If
    Next r
    RanduriTichet = rez
Gata:
End Function

' v2: Nr | Fereastra | Titlu | Actiune | Valoare | Creeaza | Timeout | Obs pe randul 1
Private Function PasiV2(ByVal wsV As Worksheet) As Variant
    Dim vv As Variant, v() As Variant
    Dim ultim As Long, n As Long, i As Long

    ultim = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
    If ultim < 2 Then Exit Function
    vv = wsV.Range(wsV.Cells(2, 1), wsV.Cells(ultim, 8)).Value
    n = UBound(vv, 1)
    ReDim v(1 To n, 1 To EditorPasi.NR_COL_PASI)
    For i = 1 To n
        v(i, EditorPasi.P_NR) = vv(i, 1)
        v(i, EditorPasi.P_ACTIV) = "DA"
        v(i, EditorPasi.P_BLOC) = "Flux"
        v(i, EditorPasi.P_FER) = vv(i, 2)
        v(i, EditorPasi.P_TITLU) = vv(i, 3)
        v(i, EditorPasi.P_ACT) = vv(i, 4)
        v(i, EditorPasi.P_VAL) = vv(i, 5)
        v(i, EditorPasi.P_CREEAZA) = vv(i, 6)
        v(i, EditorPasi.P_TIMEOUT) = vv(i, 7)
        v(i, EditorPasi.P_OBS) = vv(i, 8)
    Next i
    PasiV2 = v
End Function

' ---------------------------------------------------------------------
'  Log si Rezultate: randurile vechi le inlocuiesc pe cele din fisierul nou.
'  Formatul v2 (capul pe randul 1, fara coloana Sistem) primeste coloana goala.
' ---------------------------------------------------------------------
Private Function ImportaRanduri(ByVal wbV As Workbook, ByVal numeFoaie As String, _
                                ByVal randCap As Long, ByVal nrCol As Long) As Long
    Dim wsV As Worksheet, ws As Worksheet
    Dim vv As Variant, v() As Variant
    Dim primul As Long, ultim As Long, ultimNou As Long, n As Long, i As Long, c As Long
    Dim esteV2 As Boolean

    Set wsV = FoaieDin(wbV, numeFoaie)
    If wsV Is Nothing Then Exit Function
    esteV2 = (StrComp(CStr(wsV.Cells(1, 1).Value), "Ora", vbTextCompare) = 0)
    primul = IIf(esteV2, 2, randCap + 1)
    ' sub un filtru End(xlUp) se opreste la ultimul rand vizibil: randurile ascunse s-ar pierde
    On Error Resume Next
    If wsV.FilterMode Then wsV.ShowAllData
    On Error GoTo 0
    ultim = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
    If ultim < primul Then Exit Function

    n = ultim - primul + 1
    ReDim v(1 To n, 1 To nrCol)
    If esteV2 Then
        vv = wsV.Range(wsV.Cells(primul, 1), wsV.Cells(ultim, nrCol - 1)).Value
        For i = 1 To n
            v(i, 1) = vv(i, 1)
            v(i, 2) = ""
            For c = 2 To nrCol - 1
                v(i, c + 1) = vv(i, c)
            Next c
        Next i
    Else
        vv = wsV.Range(wsV.Cells(primul, 1), wsV.Cells(ultim, nrCol)).Value
        For i = 1 To n
            For c = 1 To nrCol
                v(i, c) = vv(i, c)
            Next c
        Next i
    End If

    Set ws = ThisWorkbook.Worksheets(numeFoaie)
    On Error Resume Next
    If ws.FilterMode Then ws.ShowAllData
    On Error GoTo 0
    ultimNou = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultimNou > randCap Then ws.Range(ws.Cells(randCap + 1, 1), ws.Cells(ultimNou, nrCol)).ClearContents
    ws.Cells(randCap + 1, 1).Resize(n, nrCol).Value = v
    ImportaRanduri = n
End Function

' ---------------------------------------------------------------------
'  Utilitare
' ---------------------------------------------------------------------
Private Function AlegeFisierVechi() As String
    Dim fd As Object

    Set fd = Application.FileDialog(3)                  ' msoFileDialogFilePicker
    With fd
        .Title = "Alege versiunea veche a robotului (de unde copiez setarile)"
        .AllowMultiSelect = False
        .InitialFileName = ThisWorkbook.Path & "\"
        .Filters.Clear
        .Filters.Add "Robot SAP (Excel cu macro-uri)", "*.xlsm"
        If .Show = -1 Then AlegeFisierVechi = .SelectedItems(1)
    End With
End Function

' Fisierul e deja deschis in Excel? Il folosesc asa (si nu il inchid la sfarsit).
Private Function RegistruDeschis(ByVal cale As String) As Workbook
    Dim wb As Workbook
    Dim nume As String

    nume = Mid$(cale, InStrRev(cale, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, cale, vbTextCompare) = 0 Then
            Set RegistruDeschis = wb
            Exit Function
        End If
        If StrComp(wb.Name, nume, vbTextCompare) = 0 Then
            Err.Raise ERR_CONFIG, "Importa", "E deschis deja un alt fisier cu acelasi nume (" & nume & "). Inchide-l si incearca din nou."
        End If
    Next wb
End Function

Private Function FoaieDin(ByVal wb As Workbook, ByVal nume As String) As Worksheet
    On Error Resume Next
    Set FoaieDin = wb.Worksheets(nume)
End Function

Private Function ColoanaCap(ByVal ws As Worksheet, ByVal rand As Long, ByVal text As String) As Long
    Dim c As Long, ultim As Long

    ultim = ws.Cells(rand, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To ultim
        If StrComp(Trim$(CStr(ws.Cells(rand, c).Value)), text, vbTextCompare) = 0 Then
            ColoanaCap = c
            Exit Function
        End If
    Next c
End Function

Private Function PrimulProfil() As String
    PrimulProfil = CStr(Setari.Profile().Item(1))
End Function
