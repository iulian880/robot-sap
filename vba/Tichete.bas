Attribute VB_Name = "Tichete"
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

Public Const DOSAR_PREGATITE As String = "RobotSAP-pregatite"   ' v4.04: formularele pregatite din timp de SENTRY
Public Const OCR_PREGATIT As String = "campuri.txt"             ' v4.04: OCR-ul pregatit al unui PDF scanat

Private mRezumat As String          ' ce a gasit ultimul PrimulTichet
Private mUltimulCamp As String       ' campul numerelor la ultima inchidere (invoice_numbers / credit note)
Private mUltimulTitlu As String      ' titlul (short_description) ultimului tichet luat (binder Spares, v3.47)
Private mUltimaStare As String       ' v3.77: starea ultimului tichet luat, ca text (Open, Awaiting Info, ...)
Private mUltimaStareCod As String    ' v3.77: codul ei (10 = Open, 18 = Awaiting Info, ...)
Private mUltimaRezolvare As String   ' v3.78: CAMPURI_REZOLVARE ale ultimului tichet (completate = rezolvat candva)
Private mUltimulInternalUser As String ' v3.78: Internal User-ul ultimului tichet (valoarea afisata)

' =====================================================================
'  Tichete - operatiile cu tichetele ServiceNow, prin API-ul REST, din
'  pagina logata a Edge-ului robotului (Browser.RuleazaScript). Doar Windows.
'
'   PrimulTichet     - primul tichet al tau, Open, cel mai vechi
'   DescarcaFormular - "Primary Attachment" -> fisier in Downloads
'   InchideTichet    - Invoice Numbers + comentariu, apoi comentariu +
'                      Resolution notes + Solved + Resolved (ca de mana)
' =====================================================================

Public Function Tabel() As String
    Tabel = Trim$(Setari.CfgOptional("TichetTabel", "x_demo_case"))
End Function

' False = nu ai niciun tichet Open. Scrie in Log ce cauta, cate a gasit, primele 5 si pe care l-a ales.
Public Function PrimulTichet(ByRef sysId As String, ByRef numar As String, ByRef atasament As String) As Boolean
    Dim p() As String

    Jurnal.Scrie "Tichet", "caut in " & Tabel() & ": " & BrowserLogica.InterogarePrimulTichet() & _
                 " (ale tale, Open, cel mai vechi deschis primul)"
    p = Split(Rezultat(BrowserLogica.ScriptPrimulTichet(Tabel()), 60) & String$(12, vbTab), vbTab)
    If p(0) = "NIMIC" Then
        mRezumat = "Niciun tichet Open al tau (gasite: " & p(1) & ")."
        Jurnal.Scrie "Tichet", mRezumat
        Exit Function
    End If
    sysId = p(1)
    numar = p(2)
    atasament = p(3)
    mUltimulTitlu = p(6)
    mUltimaStare = "Open"                       ' filtrul cere state = 10
    mUltimaStareCod = BrowserLogica.STARE_OPEN
    mUltimaRezolvare = p(9)
    mUltimulInternalUser = p(10)
    Jurnal.Scrie "Tichet", "gasite " & p(7) & " tichete; primele: " & p(8)
    If Len(p(11)) > 0 Then Jurnal.Scrie "Tichet", "sar tichetele redeschise " & p(11) & ": " & BrowserLogica.MESAJ_REDESCHIS
    mRezumat = "Tichetul ales: " & numar & vbCrLf & "Deschis: " & p(5) & vbCrLf & "Titlu: " & p(6) & vbCrLf & _
               "Primary Attachment: " & IIf(Len(p(4)) > 0, p(4), "(niciunul)") & vbCrLf & _
               "Tichete Open ale tale: " & p(7) & " (primele: " & p(8) & ")"
    Jurnal.Scrie "Tichet", "aleg " & numar & " | deschis " & p(5) & " | " & p(6) & " | formular: " & _
                 IIf(Len(p(4)) > 0, p(4), "(niciunul)") & " | sys_id " & sysId
    If Not BrowserLogica.EsteSysId(sysId) Then
        Err.Raise ERR_CONFIG, "Tichete", "ServiceNow a intors un tichet fara sys_id valid (" & Left$(sysId, 40) & ")."
    End If
    PrimulTichet = True
End Function

' Fotografia listei Open, inainte sa inchidem vreun tichet din ea.
Public Function ListaTicheteOpen() As String
    Dim offset As Long, lista As String, tabelTichete As String
    Dim p() As String

    tabelTichete = Tabel()
    Do
        Tastatura.VerificaOprire
        p = Split(Rezultat(BrowserLogica.ScriptPaginaTicheteOpen(tabelTichete, offset), 60), vbTab)
        Tastatura.VerificaOprire
        If UBound(p) <> 2 Then Err.Raise ERR_CONFIG, "Tichete", "Pagina invalida in lista de tichete Open."
        If Len(p(2)) > 0 Then lista = lista & IIf(Len(lista) > 0, ", ", "") & p(2)
        If p(1) = "GATA" Then Exit Do
        If p(1) <> "URM" Then Err.Raise ERR_CONFIG, "Tichete", "Paginare invalida in lista de tichete Open."
        offset = offset + BrowserLogica.MARIME_PAGINA_TICHETE
    Loop
    ListaTicheteOpen = BrowserLogica.ListaTicheteCurata(lista)
    Jurnal.Scrie "Tichet", "Tichete Open alocate, in coada: " & BrowserLogica.NumarTicheteInLista(ListaTicheteOpen)
End Function

' Titlul ultimului tichet luat (PrimulTichet / TichetDupaNumar): numele dosarului binder-ului Spares.
Public Function UltimulTitlu() As String
    UltimulTitlu = mUltimulTitlu
End Function

' v3.77: starea ultimului tichet luat (PrimulTichet / TichetDupaNumar), ca text si cod.
Public Function UltimaStare() As String
    UltimaStare = mUltimaStare
End Function

Public Function UltimaStareCod() As String
    UltimaStareCod = mUltimaStareCod
End Function

' v3.78: campurile rezolvarii (CAMPURI_REZOLVARE, cu |) si Internal User-ul ultimului tichet luat.
Public Function UltimaRezolvare() As String
    UltimaRezolvare = mUltimaRezolvare
End Function

Public Function UltimulInternalUser() As String
    UltimulInternalUser = mUltimulInternalUser
End Function

' Toate atasamentele tichetului (ca "Download all"), in dosar; acelasi nume de doua ori -> "nume (2).ext".
' Intoarce cate a scris.
Public Function DescarcaToateAtasamentele(ByVal sysId As String, ByVal dosar As String) As Long
    Dim js As String, nume As String, cale As String, baza As String, ext As String
    Dim p() As String, q() As String, r() As String
    Dim octeti() As Byte
    Dim i As Long, k As Long
    Dim fso As Object, st As Object

    js = BrowserLogica.ScriptListaAtasamente(Tabel(), sysId)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "sys_id neasteptat pentru atasamente: '" & Left$(sysId, 40) & "'."
    p = Split(Rezultat(js, 60), vbTab)
    Set fso = CreateObject("Scripting.FileSystemObject")   ' nume cu orice caractere (de ex. lira), nu doar ANSI
    For i = 2 To UBound(p)
        q = Split(p(i) & "|", "|")
        If BrowserLogica.EsteSysId(q(0)) Then
            r = Split(Rezultat(BrowserLogica.ScriptDescarcaAtasament(q(0)), 120) & vbTab & vbTab, vbTab)
            nume = NumeFisierSigur(r(1))
            baza = nume
            ext = ""
            If InStrRev(nume, ".") > 1 Then baza = Left$(nume, InStrRev(nume, ".") - 1): ext = Mid$(nume, InStrRev(nume, "."))
            cale = dosar & "\" & nume
            k = 1
            Do While fso.FileExists(cale)
                k = k + 1
                cale = dosar & "\" & baza & " (" & k & ")" & ext
            Loop
            If Len(r(2)) = 0 Then
                fso.CreateTextFile(cale, True).Close             ' atasament gol
            Else
                octeti = BrowserLogica.Base64Decodeaza(r(2))
                Set st = CreateObject("ADODB.Stream")
                st.Type = 1                                      ' adTypeBinary
                st.Open
                st.Write octeti
                st.SaveToFile cale, 2                            ' adSaveCreateOverWrite
                st.Close
            End If
            DescarcaToateAtasamentele = DescarcaToateAtasamentele + 1
        End If
    Next i
End Function

' Ce a gasit ultimul PrimulTichet (pentru mesaje).
Public Function Rezumat() As String
    Rezumat = mRezumat
End Function

' Tichetul ales in Panou (Config TichetAles, v3.46); "" = primul tichet Open al tau.
Public Function TichetAlesConfig() As String
    TichetAlesConfig = BrowserLogica.NumarTichetCurat(Setari.CfgOptional("TichetAles", ""))
End Function

' Tichetul ales dupa numar, cu aceleasi iesiri ca PrimulTichet. False = nu exista (vezi Rezumat).
' In lista Open verifica proprietarul si starea. Un tichet ales manual poate fi si al altui utilizator.
Public Function TichetDupaNumar(ByVal numarCerut As String, ByRef sysId As String, ByRef numar As String, _
                                ByRef atasament As String, Optional ByVal doarOpenPropriu As Boolean = False) As Boolean
    Dim js As String
    Dim p() As String

    mUltimaStare = ""
    mUltimaStareCod = ""
    mUltimaRezolvare = ""
    mUltimulInternalUser = ""
    js = BrowserLogica.ScriptTichetDupaNumarComplet(Tabel(), numarCerut, doarOpenPropriu)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Numar de tichet nevalid: '" & Left$(numarCerut, 40) & "'."
    Jurnal.Scrie "Tichet", "caut tichetul ales " & numarCerut & " in " & Tabel()
    p = Split(Rezultat(js, 60) & String$(11, vbTab), vbTab)
    If p(0) = "NIMIC" Then
        mRezumat = "Nu gasesc tichetul " & numarCerut & " in ServiceNow (" & Tabel() & ")."
        If doarOpenPropriu Then mRezumat = "Tichetul " & numarCerut & " nu mai este in lista ta de tichete Open."
        Jurnal.Scrie "Tichet", mRezumat
        Exit Function
    End If
    sysId = p(1)
    numar = p(2)
    atasament = p(3)
    mUltimulTitlu = p(7)
    mUltimaStareCod = Trim$(p(5))
    mUltimaStare = Trim$(p(6))
    If Len(mUltimaStare) = 0 Then mUltimaStare = mUltimaStareCod
    mUltimaRezolvare = p(9)
    mUltimulInternalUser = Trim$(p(10))
    mRezumat = "Tichetul ales: " & numar & vbCrLf & "Stare: " & p(6) & vbCrLf & "Titlu: " & p(7) & vbCrLf & _
               "Al lui: " & IIf(Len(p(8)) > 0, p(8), "(nimeni)") & vbCrLf & _
               "Primary Attachment: " & IIf(Len(p(4)) > 0, p(4), "(niciunul)")
    Jurnal.Scrie "Tichet", "tichetul ales " & numar & " | stare " & p(6) & " | " & p(7) & " | al lui: " & _
                 IIf(Len(p(8)) > 0, p(8), "(nimeni)") & " | formular: " & IIf(Len(p(4)) > 0, p(4), "(niciunul)") & _
                 " | sys_id " & sysId
    If Not BrowserLogica.EsteSysId(sysId) Then
        Err.Raise ERR_CONFIG, "Tichete", "ServiceNow a intors un tichet fara sys_id valid (" & Left$(sysId, 40) & ")."
    End If
    If BrowserLogica.StareTichetInchisa(p(5)) Then
        Err.Raise ERR_OPRIRE, "Tichete", "Tichetul " & numar & " e " & p(6) & ": nu il mai procesez. " & _
                  "Alege alt tichet in Panou (Tichet: Ales) sau Primul Open."
    End If
    TichetDupaNumar = True
End Function

' Intercompany_EP1 (v3.85): Description-ul tichetului si campurile lui de atasament ("camp=sys_id=nume|...",
' vezi BrowserLogica.AtasamenteFormulare).
Public Sub DescriereSiAtasamente(ByVal sysId As String, ByRef descriere As String, ByRef atasamente As String)
    Dim js As String, r As String
    Dim p As Long, q As Long

    descriere = ""
    atasamente = ""
    js = BrowserLogica.ScriptDescriereAtasamente(Tabel(), sysId)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Tichetul are un sys_id neasteptat (" & Left$(sysId, 40) & ")."
    r = Rezultat(js, 60)
    ' "OK<TAB>atasamente<TAB>description" (description fara TAB-uri, cu randuri)
    p = InStr(r, vbTab)
    If p > 0 Then q = InStr(p + 1, r, vbTab)
    If p = 0 Or q = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Raspuns neasteptat la Description-ul tichetului: " & Left$(r, 80)
    atasamente = Mid$(r, p + 1, q - p - 1)
    descriere = Mid$(r, q + 1)
End Sub

' Formularul din "Primary Attachment" -> Downloads; intoarce calea fisierului.
' v4.04: daca SENTRY l-a pregatit din timp (acelasi atasament), il ia de acolo, cu OCR-ul lui, fara alta descarcare.
Public Function DescarcaFormular(ByVal atasament As String, ByVal numar As String) As String
    Dim nume As String, cale As String, pregatit As String
    Dim dosar As String, baza As String, copie As Long
    Dim octeti() As Byte                        ' Put cu un Variant ar scrie si un antet in fisier
    Dim f As Integer

    VerificaAtasament atasament, numar
    pregatit = FormularPregatit(atasament, numar)
    If Len(pregatit) = 0 Then octeti = DescarcaAtasamentFormular(atasament, numar, nume)

    baza = Fisier.DosarDownloads() & "\RobotSAP-" & NumeFisierSigur(numar)
    dosar = baza
    Do While Len(Dir$(dosar, vbDirectory)) > 0
        copie = copie + 1
        dosar = baza & "-" & CStr(copie)
    Loop
    MkDir dosar
    If Len(pregatit) > 0 Then
        cale = dosar & "\" & Mid$(pregatit, InStrRev(pregatit, "\") + 1)
        FileCopy pregatit, cale
        If Len(Dir$(DosarPregatire(atasament, numar) & "\" & OCR_PREGATIT)) > 0 Then
            FileCopy DosarPregatire(atasament, numar) & "\" & OCR_PREGATIT, cale & "." & OCR_PREGATIT
        End If
        UitaPregatirea numar
        Jurnal.Scrie "Tichet", "formularul tichetului " & numar & " luat din pregatirea SENTRY (acelasi atasament): " & cale
        DescarcaFormular = cale
        Exit Function
    End If
    cale = dosar & "\" & nume
    f = FreeFile
    Open cale For Binary Access Write As #f
    Put #f, 1, octeti
    Close #f
    Jurnal.Scrie "Tichet", "formularul tichetului " & numar & " descarcat: " & cale
    DescarcaFormular = cale
End Function

' v4.04 (SENTRY, doar citire): formularul tichetului in Downloads\RobotSAP-pregatite\<numar>\<atasament>; intoarce calea.
Public Function DescarcaInPregatire(ByVal atasament As String, ByVal numar As String) As String
    Dim nume As String, dosar As String, cale As String
    Dim octeti() As Byte
    Dim f As Integer

    VerificaAtasament atasament, numar
    octeti = DescarcaAtasamentFormular(atasament, numar, nume)
    UitaPregatirea numar
    dosar = DosarPregatire(atasament, numar)
    Binder.FaDosar dosar
    cale = dosar & "\" & nume
    f = FreeFile
    Open cale For Binary Access Write As #f
    Put #f, 1, octeti
    Close #f
    DescarcaInPregatire = cale
End Function

' v4.04: dosarul de pregatire al tichetului (si fisierele din el) sters: tichetul s-a schimbat, a iesit din liste
' sau formularul a fost luat de robot.
Public Sub UitaPregatirea(ByVal numar As String)
    Dim cale As String

    On Error Resume Next
    cale = Fisier.DosarDownloads() & "\" & DOSAR_PREGATITE & "\" & NumeFisierSigur(numar)
    If Len(numar) > 0 And Len(Dir$(cale, vbDirectory)) > 0 Then CreateObject("Scripting.FileSystemObject").DeleteFolder cale, True
    On Error GoTo 0
End Sub

' v4.04: la pornirea SENTRY: pregatirile ramase de la o pornire de dinainte (tot dosarul RobotSAP-pregatite).
Public Sub UitaToatePregatirile()
    Dim cale As String

    On Error Resume Next
    cale = Fisier.DosarDownloads() & "\" & DOSAR_PREGATITE
    If Len(Dir$(cale, vbDirectory)) > 0 Then CreateObject("Scripting.FileSystemObject").DeleteFolder cale, True
    On Error GoTo 0
End Sub

' v4.04: dosarul cu formularul pregatit al acestui atasament.
Public Function DosarPregatire(ByVal atasament As String, ByVal numar As String) As String
    DosarPregatire = Fisier.DosarDownloads() & "\" & DOSAR_PREGATITE & "\" & NumeFisierSigur(numar) & "\" & LCase$(atasament)
End Function

' Formularul pregatit de SENTRY pentru acest atasament ("" = nu e).
Private Function FormularPregatit(ByVal atasament As String, ByVal numar As String) As String
    Dim dosar As String, f As String, gasit As String

    On Error GoTo Gata
    dosar = DosarPregatire(atasament, numar)
    If Len(Dir$(dosar, vbDirectory)) = 0 Then Exit Function
    f = Dir$(dosar & "\*.*")
    Do While Len(f) > 0
        If StrComp(f, OCR_PREGATIT, vbTextCompare) <> 0 And InStr(1, f, OCR_PREGATIT & ".", vbTextCompare) <> 1 Then
            If Len(gasit) > 0 Then Exit Function             ' mai multe fisiere: nu stiu care e; descarc din nou
            gasit = f
        End If
        f = Dir$()
    Loop
    If Len(gasit) > 0 Then FormularPregatit = dosar & "\" & gasit
Gata:
End Function

Private Sub VerificaAtasament(ByVal atasament As String, ByVal numar As String)
    If Len(atasament) = 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " nu are Primary Attachment (formularul). Ataseaza-l sau ia alt tichet."
    End If
    If Not BrowserLogica.EsteSysId(atasament) Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": Primary Attachment are un id neasteptat (" & Left$(atasament, 40) & ")."
    End If
End Sub

' Atasamentul (formular Excel sau PDF) ca octeti; nume = numele fisierului, sigur pentru Windows.
Private Function DescarcaAtasamentFormular(ByVal atasament As String, ByVal numar As String, ByRef nume As String) As Byte()
    Dim p() As String
    Dim ext As String

    p = Split(Rezultat(BrowserLogica.ScriptDescarcaAtasament(atasament), 120) & vbTab & vbTab, vbTab)
    nume = NumeFisierSigur(p(1))
    ext = LCase$(Mid$(nume, InStrRev(nume, ".") + 1))
    If ext <> "xlsx" And ext <> "xlsm" And ext <> "xls" And ext <> "pdf" Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": Primary Attachment e '" & nume & "'; se asteapta un formular Excel sau PDF."
    End If
    DescarcaAtasamentFormular = BrowserLogica.Base64Decodeaza(p(2))
End Function

' Inchide tichetul cu facturile (cate una pe rand). Verifica la sfarsit State = Resolved.
Public Sub InchideTichet(ByVal sysId As String, ByVal numar As String, ByVal facturi As String)
    Dim p() As String
    Dim camp As String

    If Not BrowserLogica.EsteSysId(sysId) Then Err.Raise ERR_CONFIG, "Tichete", "Nu stiu ce tichet sa inchid (sys_id lipsa)."
    If Len(BrowserLogica.FacturiPeRanduri(facturi)) = 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " nu se inchide: nu am citit nicio factura."
    End If
    camp = CampNumereTichet(sysId, numar)
    ' v3.79 (N3): la o reluare, numerele (si comentariul vazut de client) sunt deja pe tichet: nu le scriu inca o data
    p = Split(Rezultat(BrowserLogica.ScriptValoareCamp(Tabel(), sysId, camp), 60) & vbTab, vbTab)
    If BrowserLogica.AceleasiFacturi(p(1), facturi) Then
        Jurnal.Scrie "Tichet", "tichetul " & numar & ": " & camp & " are deja aceleasi numere: nu repet numerele si comentariul"
    Else
        Rezultat BrowserLogica.ScriptActualizeaza(Tabel(), sysId, BrowserLogica.CorpInchidere(facturi, 1, camp)), 60
    End If
    p = Split(Rezultat(BrowserLogica.ScriptActualizeaza(Tabel(), sysId, BrowserLogica.CorpInchidere(facturi, 2)), 60) & vbTab, vbTab)
    If p(1) <> "6" Then
        ' API-ul nu are voie sa schimbe State (il ignora fara eroare): ca de mana, Propose Solution > Submit
        Jurnal.Scrie "Tichet", "tichetul " & numar & ": numerele (" & camp & ") si Resolution notes scrise; State a ramas " & p(1) & _
                     " prin API, inchid din pagina (Propose Solution > Submit)"
        ProposeSolution sysId, numar, facturi
    End If
    Jurnal.Scrie "Tichet", "tichetul " & numar & " inchis (Resolved) cu: " & Replace(BrowserLogica.FacturiPeRanduri(facturi), vbLf, ", ") & _
                 " (in " & camp & ")"
End Sub

' Campul numerelor, dupa Service offering: Invoice Numbers sau, la credit note, Credit Note Numbers
' (numele lui il caut in tichet). Ultimul camp folosit: UltimulCamp (pentru Test ServiceNow).
Public Function CampNumereTichet(ByVal sysId As String, ByVal numar As String) As String
    Dim p() As String

    p = Split(Rezultat(BrowserLogica.ScriptCampuriTichet(Tabel(), sysId), 60) & vbTab & vbTab, vbTab)
    mUltimulCamp = BrowserLogica.CampNumere(p(1), p(2))
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": Service offering '" & p(1) & "' -> campul numerelor: " & _
                 IIf(Len(mUltimulCamp) > 0, mUltimulCamp, "(niciunul)") & " (campuri invoice/credit: " & p(2) & ")"
    If Len(mUltimulCamp) = 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " e de credit note ('" & p(1) & "'), dar nu gasesc campul " & _
                  "Credit Note Numbers (campuri gasite: " & p(2) & "). Inchide-l de mana si trimite-mi aceasta eroare."
    End If
    CampNumereTichet = mUltimulCamp
End Function

Public Function UltimulCamp() As String
    UltimulCamp = mUltimulCamp
End Function

' "Continua de la pasul": sys_id-ul tichetului cu numarul dat (cel din Rezultate).
Public Function SysIdDupaNumar(ByVal numar As String) As String
    Dim js As String
    Dim p() As String

    js = BrowserLogica.ScriptTichetDupaNumar(Tabel(), numar)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Numar de tichet neasteptat: '" & Left$(numar, 40) & "'."
    p = Split(Rezultat(js, 60) & vbTab, vbTab)
    If p(0) <> "OK" Or Not BrowserLogica.EsteSysId(p(1)) Then
        Err.Raise ERR_CONFIG, "Tichete", "Nu gasesc tichetul " & numar & " in ServiceNow (" & Tabel() & ")."
    End If
    Jurnal.Scrie "Tichet", "tichetul " & numar & " gasit dupa numar: sys_id " & p(1)
    SysIdDupaNumar = p(1)
End Function

' EP1 Spares (v3.48): ataseaza un PDF la tichet (inainte de Propose Solution). -> sys_id-ul atasamentului.
Public Function AtaseazaFisier(ByVal sysId As String, ByVal cale As String) As String
    Dim js As String, nume As String
    Dim p() As String

    nume = Mid$(cale, InStrRev(cale, "\") + 1)
    js = BrowserLogica.ScriptAtaseazaFisier(Tabel(), sysId, nume, Base64Fisier(cale))
    If Len(js) = 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Nu pot atasa '" & nume & "' la tichet (sys_id lipsa sau nume cu alte caractere decat litere, cifre, _ - . ( ))."
    End If
    p = Split(Rezultat(js, 120) & vbTab, vbTab)
    Jurnal.Scrie "Tichet", "atasat la tichet: " & nume
    If Not BrowserLogica.EsteSysId(p(1)) Then Err.Raise ERR_CONFIG, "Tichete", "Incarcare neconfirmata: " & nume
    AtaseazaFisier = p(1)
End Function

' Verifica toate atasamentele cu numele cerut inainte de inchiderea tichetului.
Public Function AtasamentIdentic(ByVal sysId As String, ByVal cale As String) As Boolean
    Dim nume As String, js As String, local64 As String
    Dim p() As String, q() As String, datePdf() As String
    Dim i As Long

    nume = Mid$(cale, InStrRev(cale, "\") + 1)
    js = BrowserLogica.ScriptListaAtasamente(Tabel(), sysId, nume)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Nu pot verifica atasamentul " & nume
    p = Split(Rezultat(js, 60), vbTab)
    If UBound(p) < 1 Then Err.Raise ERR_CONFIG, "Tichete", "Lista de atasamente incompleta"
    If CStr(UBound(p) - 1) <> p(1) Or UBound(p) >= 101 Then Err.Raise ERR_CONFIG, "Tichete", "Lista de atasamente incompleta"
    If UBound(p) = 1 Then Exit Function
    local64 = Base64Fisier(cale)
    For i = 2 To UBound(p)
        q = Split(p(i) & "|", "|")
        If Not BrowserLogica.EsteSysId(q(0)) Or StrComp(q(1), nume, vbTextCompare) <> 0 Then
            Err.Raise ERR_CONFIG, "Tichete", "Rezultat de atasament neasteptat pentru " & nume
        End If
        datePdf = Split(Rezultat(BrowserLogica.ScriptDescarcaAtasament(q(0)), 120), vbTab)
        If UBound(datePdf) <> 2 Then Err.Raise ERR_CONFIG, "Tichete", "Descarcare incompleta: " & nume
        If StrComp(datePdf(2), local64, vbBinaryCompare) <> 0 Then
            Err.Raise ERR_CONFIG, "Tichete", "Pe tichet exista o versiune diferita a " & nume & ". Verifica atasamentul si inlocuieste-l cu PDF-ul corect, apoi reia inchiderea."
        End If
    Next i
    AtasamentIdentic = True
End Function

' EP1 Spares (v3.48): credit limit -> tichetul pe Awaiting Info, cu comentariul dat. -> State de dupa
' (daca API-ul ignora starea, ramane cea veche: tichetul se muta de mana).
Public Function AwaitingInfo(ByVal sysId As String, ByVal numar As String, ByVal comentariu As String) As String
    Dim js As String
    Dim p() As String

    js = BrowserLogica.ScriptAwaitingInfo(Tabel(), sysId, comentariu)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Nu stiu ce tichet sa pun pe Awaiting Info (sys_id lipsa)."
    p = Split(Rezultat(js, 60) & vbTab, vbTab)
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": Awaiting Info cerut prin API, State acum " & p(1) & _
                 IIf(p(1) <> "18", " (API-ul a ignorat starea: muta tichetul pe Awaiting Info de mana)", "")
    AwaitingInfo = p(1)
End Function

' v4.09 (PT, comanda blocata de Approval Framework), ca de mana: Sales Order Numbers = comanda si comentariul (prin API),
' apoi Mark as Awaiting Info in pagina tichetului; asteapta State = Awaiting Info (18) cel mult 30 s. O problema ridica eroare
' (Flux o pune in mesaj si trece la tichetul urmator).
Public Sub CereInfoComandaBlocata(ByVal sysId As String, ByVal numar As String, ByVal comanda As String, _
                                  ByVal comentariu As String)
    Dim p() As String
    Dim camp As String, r As String, stare As String, ultimaEroare As String, corp As String
    Dim t0 As Date

    If Not BrowserLogica.EsteSysId(sysId) Then Err.Raise ERR_CONFIG, "Tichete", "Nu stiu ce tichet sa pun pe Awaiting Info (sys_id lipsa)."
    p = Split(Rezultat(BrowserLogica.ScriptCampuriSalesOrder(Tabel(), sysId), 60) & vbTab, vbTab)
    camp = BrowserLogica.CampSalesOrder(p(1))
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": campul Sales Order Numbers: " & IIf(Len(camp) > 0, camp, "(niciunul)") & _
                 " (campuri sales order: " & IIf(Len(p(1)) > 0, p(1), "-") & ")"
    If Len(camp) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "nu gasesc campul Sales Order Numbers pe tichet"
    ' la o reluare, numarul (si comentariul vazut de client) sunt deja pe tichet: nu le scriu inca o data
    p = Split(Rezultat(BrowserLogica.ScriptValoareCamp(Tabel(), sysId, camp), 60) & vbTab, vbTab)
    If BrowserLogica.AceleasiFacturi(p(1), comanda) Then
        Jurnal.Scrie "Tichet", "tichetul " & numar & ": " & camp & " are deja comanda " & comanda & ": nu repet numarul si comentariul"
    Else
        corp = BrowserLogica.CorpComandaBlocata(camp, comanda, comentariu)
        If Len(corp) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "camp Sales Order Numbers nesigur: " & Left$(camp, 40)
        Rezultat BrowserLogica.ScriptActualizeaza(Tabel(), sysId, corp), 60
        Jurnal.Scrie "Tichet", "tichetul " & numar & ": " & camp & " = " & comanda & ", comentariul: " & comentariu
    End If
    ArataTichet sysId
    r = Browser.RuleazaScript(BrowserLogica.ScriptMarkAwaitingInfo(numar, comentariu), 75)
    If Left$(r, 6) = "EROARE" Then Err.Raise ERR_CONFIG, "Tichete", "Mark as Awaiting Info: " & BrowserLogica.MesajEroareTichet(r)
    If Left$(r, 2) <> "OK" Then
        Err.Raise ERR_CONFIG, "Tichete", "Sales Order Numbers si comentariul sunt scrise, dar nu am gasit in pagina " & _
                  Mid$(r, InStr(r & vbTab, vbTab) + 1) & "; apasa de mana Mark as Awaiting Info"
    End If
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": " & Mid$(r, 4)
    ' Mark as Awaiting Info e apasat: o eroare trecatoare la citire nu opreste asteptarea
    t0 = Now
    stare = "?"
    Do
        Sleep 1000
        r = Browser.RuleazaScript(BrowserLogica.ScriptStareTichet(Tabel(), sysId), 30)
        If Left$(r, 2) = "OK" Then
            stare = Split(r & vbTab, vbTab)(1)
            If stare = BrowserLogica.STARE_AWAITING_INFO Then
                Jurnal.Scrie "Tichet", "tichetul " & numar & " e pe Awaiting Info, cu comanda " & comanda
                Exit Sub
            End If
        Else
            ultimaEroare = BrowserLogica.MesajEroareTichet(r)
        End If
        If (Now - t0) * 86400 > 30 Then Exit Do
        DoEvents
    Loop
    Err.Raise ERR_CONFIG, "Tichete", "am apasat Mark as Awaiting Info, dar State e tot " & stare & " dupa 30 s" & _
              IIf(Len(ultimaEroare) > 0, " (ultima citire: " & ultimaEroare & ")", "") & _
              "; Sales Order Numbers si comentariul sunt scrise"
End Sub

' v3.79: numerele deja completate pe tichet (Sales Order / Invoice / Credit Note Numbers), ca text pentru mesaje;
' "" = niciunul. O citire care nu merge opreste tichetul (fara sa stiu, nu il procesez).
Public Function NumereDejaPeTichet(ByVal sysId As String) As String
    Dim js As String
    Dim p() As String

    js = BrowserLogica.ScriptNumereTichet(Tabel(), sysId)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Numerele tichetului: sys_id nevalid (" & Left$(sysId, 40) & ")."
    p = Split(Rezultat(js, 60) & vbTab, vbTab)
    NumereDejaPeTichet = BrowserLogica.NumerePeTichet(p(1))
End Function

' EP1 Spares (v3.48): tichetul e de credit note (Service offering cu "credit")?
Public Function EsteCreditNote(ByVal sysId As String) As Boolean
    Dim p() As String

    If Not BrowserLogica.EsteSysId(sysId) Then Exit Function
    p = Split(Rezultat(BrowserLogica.ScriptCampuriTichet(Tabel(), sysId), 60) & vbTab & vbTab, vbTab)
    EsteCreditNote = (InStr(1, p(1), "credit", vbTextCompare) > 0)
End Function

' Continutul unui fisier ca base64, pe un singur rand (ADODB: cai cu orice caractere).
Private Function Base64Fisier(ByVal cale As String) As String
    Dim st As Object, el As Object

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1                                        ' adTypeBinary
    st.Open
    st.LoadFromFile cale
    Set el = CreateObject("MSXML2.DOMDocument").createElement("b")
    el.DataType = "bin.base64"
    el.nodeTypedValue = st.Read
    st.Close
    Base64Fisier = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

' Pagina tichetului, butonul Propose Solution, apoi Submit in fereastra lui; asteapta State = Resolved (6).
Private Sub ProposeSolution(ByVal sysId As String, ByVal numar As String, ByVal facturi As String)
    Dim r As String, stare As String, ultimaEroare As String
    Dim t0 As Date

    ArataTichet sysId
    r = Browser.RuleazaScript(BrowserLogica.ScriptProposeSolution(facturi, numar), 75)
    If Left$(r, 6) = "EROARE" Then Err.Raise ERR_CONFIG, "Tichete", "Propose Solution: " & BrowserLogica.MesajEroareTichet(r)
    If Left$(r, 2) <> "OK" Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " are facturile scrise, dar nu am gasit in pagina " & _
                  Mid$(r, InStr(r & vbTab, vbTab) + 1) & ". Apasa de mana Propose Solution > Submit in ServiceNow."
    End If
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": " & Mid$(r, 4)
    ' Submit e apasat: o eroare trecatoare la citire nu opreste asteptarea (Now, nu Timer: fara probleme la miezul noptii)
    t0 = Now
    stare = "?"
    Do
        Sleep 1000
        r = Browser.RuleazaScript(BrowserLogica.ScriptStareTichet(Tabel(), sysId), 30)
        If Left$(r, 2) = "OK" Then
            stare = Split(r & vbTab, vbTab)(1)
            If stare = "6" Then Exit Sub
        Else
            ultimaEroare = BrowserLogica.MesajEroareTichet(r)
        End If
        If (Now - t0) * 86400 > 30 Then Exit Do
        DoEvents
    Loop
    Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": am apasat Propose Solution > Submit, dar State e tot " & stare & _
              " (nu Resolved) dupa 30 s. Daca fereastra Propose Solution a ramas deschisa, ii lipseste un camp obligatoriu" & IIf(Len(ultimaEroare) > 0, " (ultima citire: " & ultimaEroare & ")", "") & _
              ". Verifica-l de mana in ServiceNow."
End Sub

' Pagina tichetului in Edge (doar ca sa-l vezi).
Public Sub ArataTichet(ByVal sysId As String)
    InchideTaburiVechi                          ' v3.82: ServiceNow tine doar un numar limitat de taburi
    Browser.Deschide Browser.Adresa() & "/now/cwf/agent/record/" & Tabel() & "/" & sysId
End Sub

' v3.82: taburile de tichete din Workspace (Edge-ul robotului) se inchid inainte de un tichet nou (Config TichetInchideTaburi).
' O problema ajunge doar in Log: tichetul se deschide oricum.
Private Sub InchideTaburiVechi()
    Dim r As String, motiv As String
    Dim p() As String

    If Not Setari.CfgBoolOptional("TichetInchideTaburi", True) Then Exit Sub
    On Error Resume Next
    r = Browser.RuleazaScript(BrowserLogica.ScriptInchideTaburi(), 40)
    If Err.Number <> 0 Then motiv = Err.Description
    Err.Clear
    On Error GoTo 0
    If Len(motiv) > 0 Then
        Jurnal.Scrie "Tichet", "taburile vechi din Workspace nu s-au inchis (deschid tichetul oricum): " & Left$(motiv, 200)
        Exit Sub
    End If
    p = Split(r & vbTab & vbTab & vbTab, vbTab)
    If p(0) <> "OK" Then
        Jurnal.Scrie "Tichet", "taburile vechi din Workspace: " & Left$(Replace(r, vbTab, " "), 200)
    ElseIf Val(p(1)) > 0 Or Len(p(3)) > 0 Then
        Jurnal.Scrie "Tichet", "Workspace: am inchis " & p(1) & " taburi vechi" & IIf(Len(p(2)) > 0, " (" & Left$(p(2), 300) & ")", "") & _
                     IIf(Len(p(3)) > 0, "; lasat deschis: " & Left$(p(3), 200), "")
    End If
End Sub

' Butonul "Test ServiceNow" (Panou, v3.40): tot drumul tichetelor pe un tichet ales de tine, CU
' inchidere reala de proba: Edge + logarea, primul tichet Open (propus), formularul (in Downloads),
' pagina tichetului, apoi "1" in Invoice Numbers / Credit Note Numbers (dupa Service offering),
' comentariul "1", Resolution notes "1" si Propose Solution > Submit. Tichetul il redeschizi de mana.
Public Sub TestServiceNow()
    Dim raport As String, pas As String, motiv As String, ales As String
    Dim sysId As String, numar As String, atasament As String, cale As String
    Dim numarPrim As String
    Dim inchis As Boolean, confirmat As Boolean

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza acum. Testul ServiceNow merge doar cand robotul sta.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    On Error GoTo Esec
    Jurnal.Scrie "Test ServiceNow", "START"

    pas = "1. Edge-ul robotului si logarea in ServiceNow"
    Interfata.Stare "Test ServiceNow: " & pas & "..."
    Browser.Porneste
    raport = raport & "OK   " & pas & vbCrLf

    pas = "2. Primul tichet Open (al tau, cel mai vechi)"
    Interfata.Stare "Test ServiceNow: " & pas & "..."
    If PrimulTichet(sysId, numarPrim, atasament) Then
        raport = raport & "OK   " & pas & ": " & numarPrim & vbCrLf
    Else
        raport = raport & "--   " & pas & ": niciunul (" & Rezumat() & ")" & vbCrLf
    End If

    ales = Trim$(InputBox("Pe ce tichet fac inchiderea de PROBA?" & vbCrLf & vbCrLf & _
                          "Scriu '1' la Invoice Numbers (sau Credit Note Numbers), la comentariu (il vede si clientul) " & _
                          "si la Resolution notes, apoi Propose Solution > Submit. Tichetul devine Resolved; il redeschizi tu de mana." & _
                          vbCrLf & vbCrLf & "Numarul tichetului (gol / Cancel = opresc testul aici):", "Robot SAP - Test ServiceNow", numarPrim))
    If Len(ales) = 0 Then
        raport = raport & "--   Inchiderea de proba: anulata de tine (nu am scris nimic in ServiceNow)" & vbCrLf
        GoTo Gata
    End If
    ales = UCase$(ales)
    If Not BrowserLogica.EsteNumarTichet(ales) Then Err.Raise ERR_CONFIG, "Tichete", "'" & ales & "' nu e un numar de tichet (de ex. AFC0003822)."
    numar = ales
    If StrComp(numar, numarPrim, vbTextCompare) <> 0 Then
        pas = "2b. Tichetul " & numar & " in ServiceNow"
        sysId = SysIdDupaNumar(numar)
        atasament = ""
        raport = raport & "OK   " & pas & vbCrLf
    End If
    If MsgBox("Inchid ca PROBA tichetul " & numar & ":" & vbCrLf & _
              "- '1' la Invoice Numbers sau Credit Note Numbers (dupa Service offering)" & vbCrLf & _
              "- comentariul '1' (vizibil si pentru client) si Resolution notes '1'" & vbCrLf & _
              "- Propose Solution > Submit: tichetul devine Resolved" & vbCrLf & vbCrLf & _
              "Il redeschizi tu de mana dupa test. Continui?", _
              vbYesNo + vbDefaultButton2 + vbExclamation, "Robot SAP - Test ServiceNow") <> vbYes Then
        raport = raport & "--   Inchiderea de proba: anulata de tine (nu am scris nimic in ServiceNow)" & vbCrLf
        GoTo Gata
    End If
    confirmat = True

    pas = "3. Formularul (Primary Attachment) in Downloads"
    If Len(atasament) > 0 Then
        Interfata.Stare "Test ServiceNow: " & pas & "..."
        cale = DescarcaFormular(atasament, numar)
        raport = raport & "OK   " & pas & ": " & Mid$(cale, InStrRev(cale, "\") + 1) & vbCrLf
    Else
        raport = raport & "--   " & pas & ": sarit (tichet ales de tine)" & vbCrLf
    End If

    pas = "4. Pagina tichetului " & numar
    Interfata.Stare "Test ServiceNow: " & pas & "..."
    ArataTichet sysId
    raport = raport & "OK   " & pas & vbCrLf

    pas = "5. Inchiderea de proba ('1', Propose Solution > Submit)"
    Interfata.Stare "Test ServiceNow: " & pas & "..."
    InchideTichet sysId, numar, "1"
    inchis = True
    raport = raport & "OK   " & pas & ": Resolved, '1' scris in " & UltimulCamp() & vbCrLf & _
             "     Redeschide de mana tichetul " & numar & "." & vbCrLf

Gata:
    Jurnal.Scrie "Test ServiceNow", Replace(raport, vbCrLf, " | ")
    Interfata.StareFinala "Test ServiceNow: " & IIf(inchis, "totul merge (tichetul " & numar & " inchis ca proba)", "fara inchidere de proba"), True
    MsgBox "TEST SERVICENOW" & vbCrLf & vbCrLf & raport, vbInformation, "Robot SAP - Test ServiceNow"
    Exit Sub
Esec:
    motiv = Err.Description                     ' inainte de Jurnal.Scrie, care sterge Err
    raport = raport & "EROARE   " & pas & ":" & vbCrLf & "         " & motiv & vbCrLf
    Jurnal.Scrie "Test ServiceNow", Replace(raport, vbCrLf, " | ")
    Interfata.StareFinala "Test ServiceNow oprit la " & pas & ": " & motiv, False
    MsgBox "TEST SERVICENOW" & vbCrLf & vbCrLf & raport & _
           IIf(confirmat, vbCrLf & "Verifica tichetul " & numar & " in ServiceNow: poate are deja '1' scris.", ""), _
           vbExclamation, "Robot SAP - Test ServiceNow"
End Sub

' Meniul Teste (Panou): primul tichet + formularul, doar citire.
Public Sub TestCitire()
    Dim sysId As String, numar As String, atasament As String, cale As String

    On Error GoTo Esec
    Browser.Porneste
    If Not PrimulTichet(sysId, numar, atasament) Then
        MsgBox "Legatura merge, dar nu ai niciun tichet Open." & vbCrLf & Rezumat(), vbInformation, "Robot SAP - tichete"
        Exit Sub
    End If
    ArataTichet sysId
    cale = DescarcaFormular(atasament, numar)
    MsgBox Rezumat() & vbCrLf & vbCrLf & "Formularul descarcat: " & cale & vbCrLf & vbCrLf & _
           "Nu am schimbat nimic in ServiceNow.", vbInformation, "Robot SAP - tichete"
    Exit Sub
Esec:
    MsgBox "Citirea tichetului nu merge:" & vbCrLf & Err.Description, vbExclamation, "Robot SAP - tichete"
End Sub

' Meniul unelte (Panou, v3.46): "Proba tichet ales" - tichetul dupa numar, pagina lui si formularul
' in Downloads. Nu atinge SAP si nu scrie nimic in ServiceNow.
Public Sub ProbaTichetAles()
    Dim v As Variant, cerut As String, motiv As String
    Dim sysId As String, numar As String, atasament As String, cale As String

    If Flux.InRulare Then Exit Sub
    v = InputBox("Numarul tichetului pentru proba (de ex. AFC0123456):" & vbCrLf & vbCrLf & _
                 "Robotul il deschide in Edge-ul lui si ii descarca formularul. Nu scrie nimic in ServiceNow.", _
                 "Robot SAP - Proba tichet ales", TichetAlesConfig())
    If Len(Trim$(CStr(v))) = 0 Then Exit Sub
    cerut = BrowserLogica.NumarTichetCurat(CStr(v))
    If Len(cerut) = 0 Then
        MsgBox "Numar de tichet nevalid (de ex. AFC0123456).", vbExclamation, "Robot SAP - tichete"
        Exit Sub
    End If
    On Error GoTo Esec
    Browser.Porneste
    If Not TichetDupaNumar(cerut, sysId, numar, atasament) Then
        MsgBox Rezumat(), vbExclamation, "Robot SAP - Proba tichet ales"
        Exit Sub
    End If
    ArataTichet sysId
    cale = DescarcaFormular(atasament, numar)
    MsgBox Rezumat() & vbCrLf & vbCrLf & "Formularul descarcat: " & cale & vbCrLf & vbCrLf & _
           "Nu am schimbat nimic in ServiceNow.", vbInformation, "Robot SAP - Proba tichet ales"
    Exit Sub
Esec:
    motiv = Err.Description                       ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Jurnal.Scrie "Tichet", "proba tichetului ales " & cerut & " nu merge: " & motiv
    On Error GoTo 0
    MsgBox "Proba tichetului ales nu merge:" & vbCrLf & motiv, vbExclamation, "Robot SAP - Proba tichet ales"
End Sub

' Meniul unelte (v3.75): "Diagnostic aprobare" - doar citire, inainte de automatizarea Initiate Approval
' (JackR_EP1). Citeste campurile tichetului legate de utilizator / aprobare, aprobarile (sysapproval_approver)
' si intrarile din Activity cu "approv", apoi pagina tichetului (butoanele, Activity). Daca vrei, apasa si
' "Initiate Approval", descrie fereastra si o inchide cu X (Close dialog), fara Request Approval. Raportul: Log si un
' fisier .txt in Downloads. Nu atinge SAP si nu scrie nimic in ServiceNow.
Public Sub DiagnosticAprobare()
    Const TITLU As String = "Robot SAP - Diagnostic aprobare"
    Dim v As Variant, cerut As String, motiv As String, pas As String
    Dim sysId As String, raport As String, cale As String, js As String
    Dim p() As String
    Dim fereastra As Boolean

    If Flux.InRulare Then
        MsgBox "Robotul ruleaza acum. Diagnosticul merge doar cand robotul sta.", vbInformation, TITLU
        Exit Sub
    End If
    v = InputBox("Numarul tichetului pentru diagnosticul de aprobare (de ex. AFC0123456):" & vbCrLf & vbCrLf & _
                 "Robotul citeste tichetul si pagina lui. Nu scrie nimic in ServiceNow.", TITLU, TichetAlesConfig())
    If Len(Trim$(CStr(v))) = 0 Then Exit Sub
    cerut = BrowserLogica.NumarTichetCurat(CStr(v))
    If Len(cerut) = 0 Then
        MsgBox "Numar de tichet nevalid (de ex. AFC0123456).", vbExclamation, TITLU
        Exit Sub
    End If
    fereastra = (MsgBox("Deschid si fereastra Initiate Approval a tichetului " & cerut & ", ca sa vad ce campuri are?" & vbCrLf & vbCrLf & _
                        "Robotul apasa Initiate Approval, citeste fereastra si o inchide cu X (Close dialog). " & _
                        "NU apasa Request Approval si nu trimite nimic." & vbCrLf & vbCrLf & _
                        "Nu = doar citesc tichetul si pagina lui.", vbYesNo + vbDefaultButton2 + vbQuestion, TITLU) = vbYes)

    On Error GoTo Esec
    Jurnal.Scrie "Diagnostic aprobare", "START " & cerut & IIf(fereastra, " (cu fereastra Initiate Approval)", "")
    pas = "Edge-ul robotului si logarea in ServiceNow"
    Interfata.Stare "Diagnostic aprobare " & cerut & ": " & pas & "..."
    Browser.Porneste
    pas = "tichetul " & cerut & " in ServiceNow"
    sysId = SysIdDupaNumar(cerut)
    raport = "DIAGNOSTIC APROBARE " & cerut & "  (" & Format$(Now, "dd.mm.yyyy hh:nn") & ", tabel " & Tabel() & _
             ", sys_id " & sysId & ")" & vbCrLf & "Doar citire: nu am scris nimic in ServiceNow." & vbCrLf

    pas = "campurile, aprobarile si Activity (API)"
    Interfata.Stare "Diagnostic aprobare " & cerut & ": " & pas & "..."
    js = BrowserLogica.ScriptDiagAprobareDate(Tabel(), sysId)
    p = Split(Rezultat(js, 60) & vbTab & vbTab & vbTab & vbTab, vbTab)
    raport = raport & vbCrLf & "CAMPURILE TICHETULUI (utilizator / aprobare):" & vbCrLf & ListaDiag(p(1), " ; ") & _
             vbCrLf & "APROBARI (sysapproval_approver: stare | aprobator | creata):" & vbCrLf & ListaDiag(p(2), " ; ") & _
             vbCrLf & "ACTIVITY CU 'approv' (data | camp | text):" & vbCrLf & ListaDiag(p(3), " ; ")

    pas = "pagina tichetului" & IIf(fereastra, " si fereastra Initiate Approval", "")
    Interfata.Stare "Diagnostic aprobare " & cerut & ": " & pas & "..."
    ArataTichet sysId
    js = BrowserLogica.ScriptDiagAprobarePagina(cerut, fereastra)
    p = Split(Rezultat(js, 90) & vbTab & vbTab & vbTab & vbTab & vbTab, vbTab)
    raport = raport & vbCrLf & "PAGINA: " & p(1) & vbCrLf & "BUTOANE VIZIBILE:" & vbCrLf & ListaDiag(p(2), " / ") & _
             vbCrLf & "TEXTE CU 'approv' PE PAGINA:" & vbCrLf & ListaDiag(p(3), " / ") & _
             vbCrLf & "FEREASTRA INITIATE APPROVAL:" & vbCrLf & ListaDiag(p(4), " # ")

    cale = Fisier.DosarDownloads() & "\RobotSAP-diagnostic-aprobare-" & cerut & ".txt"
    Capturi.ScrieText cale, raport
    Jurnal.Scrie "Diagnostic aprobare", Left$(Replace(raport, vbCrLf, " | "), 4000)
    Interfata.StareFinala "Diagnostic aprobare " & cerut & ": gata, raportul e in Downloads", True
    MsgBox Left$(raport, 1500) & IIf(Len(raport) > 1500, vbCrLf & "...", "") & vbCrLf & vbCrLf & _
           "Raportul complet: " & cale, vbInformation, TITLU
    Exit Sub
Esec:
    motiv = Err.Description                       ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Jurnal.Scrie "Diagnostic aprobare", "oprit la " & pas & ": " & motiv
    Interfata.StareFinala "Diagnostic aprobare oprit la " & pas & ": " & motiv, False
    On Error GoTo 0
    MsgBox "Diagnosticul de aprobare s-a oprit la " & pas & ":" & vbCrLf & motiv & vbCrLf & vbCrLf & _
           "Nu am scris nimic in ServiceNow." & IIf(fereastra, " Daca fereastra Initiate Approval a ramas deschisa, " & _
           "inchide-o cu X (Close dialog), NU cu Request Approval.", ""), vbExclamation, TITLU
End Sub

' ---------------------------------------------------------------------
'  v3.78: aprobarea ServiceNow (Initiate Approval) pentru tichetele EP1
'  cu un Internal User din Config (AprobareInternalUser, v3.83: lista cu ";").
' ---------------------------------------------------------------------
' Starea aprobarii tichetului (BrowserLogica.APROBARE_*), doar citire; detalii = ce a vazut, pentru Log.
Public Function StareAprobare(ByVal sysId As String, ByRef detalii As String) As String
    Dim js As String
    Dim p() As String

    js = BrowserLogica.ScriptAprobareStare(Tabel(), sysId)
    If Len(js) = 0 Then Err.Raise ERR_CONFIG, "Tichete", "Aprobare: sys_id nevalid (" & Left$(sysId, 40) & ")."
    p = Split(Rezultat(js, 60) & String$(5, vbTab), vbTab)
    detalii = "approval '" & IIf(Len(p(1)) > 0, p(1), "-") & "' | aprobatori: " & _
              IIf(p(2) = "OK", IIf(Len(p(3)) > 0, p(3), "niciunul"), p(2)) & " | state " & p(4)
    StareAprobare = BrowserLogica.StareAprobare(p(1), p(2) = "OK", p(3), p(4))
End Function

' Initiate Approval pe pagina tichetului: Approvers = approver, Comments = comentariu, toate fisierele bifate (pe
' toate paginile). In Test completeaza si inchide cu X, fara trimitere. In Real, cu confirma, iti arata ce a
' completat si trimite (Request Approval) doar dupa Da. Daca robotul nu poate completa ceva, iti lasa fereastra
' si o completezi tu. -> "TRIMIS" | "MANUAL" (trimis de tine) | "TEST" | "DEJA" (pagina arata deja aprobarea).
' Nu ai confirmat / ai renuntat -> Err ERR_CONFIG, fereastra inchisa cu X.
Public Function InitiazaAprobare(ByVal numar As String, ByVal sysId As String, ByVal approver As String, _
                                 ByVal comentariu As String, ByVal test As Boolean, ByVal confirma As Boolean) As String
    Const TITLU As String = "Robot SAP - Initiate Approval"
    Dim js As String, r As String, intrebare As String
    Dim p() As String
    Dim raspuns As Long

    js = BrowserLogica.ScriptAprobarePregateste(numar, approver, comentariu)
    If Len(js) = 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Aprobare: tichetul '" & numar & "' sau aprobatorul '" & approver & _
                  "' (Config AprobareApprover) nu sunt valide."
    End If
    ArataTichet sysId
    r = Browser.RuleazaScript(js, 240)
    p = Split(r & String$(6, vbTab), vbTab)
    Jurnal.Scrie "Aprobare", "Initiate Approval " & numar & ": " & Replace(Left$(r, 300), vbTab, " | ")
    Select Case p(0)
        Case "GATA"
            If test Then
                InchideAprobare numar
                InitiazaAprobare = "TEST"
                Exit Function
            End If
            If confirma Then
                intrebare = "Trimit tichetul " & numar & " la aprobare (Request Approval)?" & vbCrLf & vbCrLf & _
                            "Approvers: " & p(1) & vbCrLf & "Comments: " & comentariu & vbCrLf & _
                            "Fisiere bifate: " & p(3) & " (pe " & p(4) & " pagini)" & vbCrLf & vbCrLf & _
                            "Trimit automat in " & BrowserLogica.SECUNDE_CONFIRMARE_APROBARE & " s daca nu apesi nimic." & vbCrLf & _
                            "Da = trimit acum; tichetul se sare pana la aprobare (nu intra in SAP)." & vbCrLf & _
                            "Nu = inchid fereastra fara trimitere si sar tichetul."
                On Error Resume Next
                AppActivate Application.Caption
                On Error GoTo 0
                raspuns = IntrebareCuTimp(intrebare, TITLU, BrowserLogica.SECUNDE_CONFIRMARE_APROBARE)
                Jurnal.Scrie "Aprobare", "Request Approval " & numar & ": " & BrowserLogica.SursaRaspunsAprobare(raspuns)
                If Not BrowserLogica.TrimiteDupaRaspuns(raspuns) Then
                    InchideAprobare numar
                    Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": nu ai confirmat trimiterea la aprobare. " & _
                              "Fereastra Initiate Approval s-a inchis fara trimitere; tichetul nu a intrat in SAP."
                End If
            End If
            r = Browser.RuleazaScript(BrowserLogica.ScriptAprobareTrimite(numar), 60)
            Jurnal.Scrie "Aprobare", "Request Approval " & numar & ": " & Replace(Left$(r, 200), vbTab, " | ")
            If Left$(r, 2) <> "OK" Then
                Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": Request Approval nu s-a putut confirma (" & _
                          Replace(Mid$(r, InStr(r & vbTab, vbTab) + 1), vbTab, " ") & "). Verifica tichetul de mana: " & _
                          "poate s-a trimis. Tichetul nu a intrat in SAP."
            End If
            InitiazaAprobare = "TRIMIS"
        Case "DEJA"
            InitiazaAprobare = "DEJA"
        Case "NUGASIT"
            If test Then
                InchideAprobare numar
                Err.Raise ERR_CONFIG, "Tichete", "Test Initiate Approval " & numar & ": nu am putut completa fereastra (" & p(1) & ")."
            End If
            InitiazaAprobare = AprobareDeMana(numar, approver, comentariu, p(1))
        Case Else
            If Left$(r, 6) = "EROARE" Then
                On Error Resume Next
                InchideAprobare numar
                On Error GoTo 0
                Err.Raise ERR_CONFIG, "Tichete", "Initiate Approval " & numar & ": " & BrowserLogica.MesajEroareTichet(r)
            End If
            Err.Raise ERR_CONFIG, "Tichete", "Initiate Approval " & numar & ": raspuns neasteptat din pagina (" & Left$(r, 120) & ")."
    End Select
End Function

' Robotul nu a putut completa fereastra (de ex. lista Approvers nu raspunde): o completezi tu, cu comentariul in
' clipboard. OK = ai trimis (Request Approval); Cancel = robotul inchide fereastra cu X si sare tichetul.
Private Function AprobareDeMana(ByVal numar As String, ByVal approver As String, ByVal comentariu As String, _
                                ByVal motiv As String) As String
    Clipboard.Pune comentariu
    On Error Resume Next
    AppActivate Application.Caption
    On Error GoTo 0
    If MsgBox("Initiate Approval pe tichetul " & numar & ": nu am putut completa singur fereastra (" & motiv & ")." & _
              vbCrLf & vbCrLf & "Completeaz-o tu in Edge-ul robotului (Initiate Approval, daca fereastra nu e deschisa):" & vbCrLf & _
              "  - Approvers: " & approver & vbCrLf & "  - Comments: comentariul e in clipboard (Ctrl+V)" & vbCrLf & _
              "  - bifeaza toate fisierele, pe toate paginile" & vbCrLf & "  - apasa Request Approval" & vbCrLf & vbCrLf & _
              "OK = am trimis (tichetul se sare pana la aprobare). Cancel = inchide fereastra si sari tichetul.", _
              vbOKCancel + vbDefaultButton2 + vbExclamation + vbSystemModal, "Robot SAP - Initiate Approval") = vbOK Then
        Jurnal.Scrie "Aprobare", "Initiate Approval " & numar & ": completata si trimisa de tine (" & motiv & ")"
        AprobareDeMana = "MANUAL"
        Exit Function
    End If
    InchideAprobare numar
    Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": nu s-a trimis la aprobare (robotul nu a putut completa " & _
              "fereastra: " & motiv & "). Tichetul nu a intrat in SAP."
End Function

' Da / Nu cu timp limita (MessageBoxTimeoutW): intoarce vbYes, vbNo sau BrowserLogica.RASPUNS_TIMEOUT (niciun clic).
' Daca functia Windows nu merge, intrebarea ramane fara timp limita (MsgBox), iar Log-ul o spune.
' v3.81 (SENTRY MODE): tichetul nealocat devine al tau, ca de mana: intai recitesc tichetul (un coleg l-a putut lua intre
' timp: atunci nu-l ating), apoi pagina lui si butonul Assign to me, apoi astept cel mult 30 s ca API-ul sa-l arate alocat
' tie. -> starea tichetului dupa alocare (codul, de ex. 1 = New, 10 = Open). Altfel Err ERR_CONFIG.
Public Function AssignToMe(ByVal numar As String, ByVal sysId As String) As String
    Dim r As String, ultim As String
    Dim f As Variant
    Dim t0 As Date

    If Not BrowserLogica.EsteSysId(sysId) Then Err.Raise ERR_CONFIG, "Tichete", "Assign to me: sys_id nevalid pentru " & numar & "."
    f = Split(RandTichetSentry(sysId) & "|||||", "|")
    If CStr(f(3)) = "EU" Then
        Jurnal.Scrie "Tichet", "tichetul " & numar & " e deja al tau (stare " & f(2) & "): fara Assign to me"
        AssignToMe = CStr(f(2))
        Exit Function
    End If
    If Len(CStr(f(3))) > 0 Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " a fost luat intre timp de altcineva: nu il ating."
    End If
    If CStr(f(2)) <> BrowserLogica.STARE_NEW And CStr(f(2)) <> BrowserLogica.STARE_OPEN Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & " are acum starea " & f(2) & " (nu New / Open): nu il iau."
    End If
    ArataTichet sysId
    r = Browser.RuleazaScript(BrowserLogica.ScriptAssignToMe(numar), 45)
    If Left$(r, 6) = "EROARE" Then Err.Raise ERR_CONFIG, "Tichete", "Assign to me: " & BrowserLogica.MesajEroareTichet(r)
    If Left$(r, 2) <> "OK" Then
        Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": nu am gasit in pagina " & Mid$(r, InStr(r & vbTab, vbTab) + 1) & _
                  ". Nu am apasat Assign to me."
    End If
    Jurnal.Scrie "Tichet", "tichetul " & numar & ": Assign to me apasat; astept alocarea"
    ' butonul e apasat: o citire nereusita nu opreste asteptarea (Now, nu Timer: fara probleme la miezul noptii)
    t0 = Now
    Do
        Sleep 1000
        ultim = ""
        On Error Resume Next
        ultim = RandTichetSentry(sysId)
        On Error GoTo 0
        f = Split(ultim & "|||||", "|")
        If CStr(f(3)) = "EU" Then
            Jurnal.Scrie "Tichet", "tichetul " & numar & " e acum al tau (stare " & f(2) & ")"
            AssignToMe = CStr(f(2))
            Exit Function
        End If
        If Left$(CStr(f(3)), 5) = "ALTUL" Then
            Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": dupa Assign to me e alocat altcuiva. Verifica-l de mana."
        End If
        If (Now - t0) * 86400 > 30 Then Exit Do
        DoEvents
    Loop
    Err.Raise ERR_CONFIG, "Tichete", "Tichetul " & numar & ": am apasat Assign to me, dar dupa 30 s nu e alocat tie. Verifica-l de mana."
End Function

' Randul tichetului ca in listele Sentry ("numar|sys_id|state|EU / gol / ALTUL|rezolvare|opened_at|sys_updated_on").
Private Function RandTichetSentry(ByVal sysId As String) As String
    Dim p() As String

    p = Split(Rezultat(BrowserLogica.ScriptTicheteSentry(Tabel(), "sys_id=" & LCase$(sysId)), 60) & vbTab & vbTab & vbTab, vbTab)
    If p(1) <> "1" Then Err.Raise ERR_CONFIG, "Tichete", "Nu gasesc tichetul (sys_id " & Left$(sysId, 40) & ") in " & Tabel() & "."
    RandTichetSentry = p(3)
End Function

Public Function IntrebareCuTimp(ByVal text As String, ByVal titlu As String, ByVal secunde As Long) As Long
    Const MB_SETFOREGROUND As Long = &H10000
    Dim stil As Long

    stil = vbYesNo + vbDefaultButton2 + vbQuestion + vbSystemModal
    On Error GoTo FaraTimp
    IntrebareCuTimp = MessageBoxTimeoutW(0, StrPtr(text), StrPtr(titlu), stil + MB_SETFOREGROUND, 0, secunde * 1000)
    If IntrebareCuTimp <> 0 Then Exit Function
FaraTimp:
    On Error GoTo 0
    Jurnal.Scrie "Aprobare", "intrebarea cu " & secunde & " s nu a mers (MessageBoxTimeoutW): intreb fara timp limita"
    IntrebareCuTimp = MsgBox(text, stil, titlu)
End Function

' Inchide fereastra Initiate Approval cu X (fara Request Approval); o problema doar in Log.
Private Sub InchideAprobare(ByVal numar As String)
    Dim r As String

    On Error Resume Next
    r = Browser.RuleazaScript(BrowserLogica.ScriptAprobareInchide(), 30)
    If Err.Number <> 0 Then r = "EROARE " & Err.Description
    On Error GoTo 0
    Jurnal.Scrie "Aprobare", "fereastra Initiate Approval " & numar & " inchisa cu X: " & Replace(Left$(r, 200), vbTab, " | ")
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' Diagnostic aprobare: "a ; b" -> un element pe rand, cu "  - " in fata; gol sau "-" -> "  (nimic)".
Private Function ListaDiag(ByVal s As String, ByVal sep As String) As String
    s = Trim$(s)
    If Len(s) = 0 Or s = "-" Then
        ListaDiag = "  (nimic)" & vbCrLf
    Else
        ListaDiag = "  - " & Replace(s, sep, vbCrLf & "  - ") & vbCrLf
    End If
End Function

' Ruleaza scriptul; "EROARE..." devine o eroare cu mesaj clar.
Private Function Rezultat(ByVal js As String, ByVal timeoutSec As Double) As String
    Dim r As String

    r = Browser.RuleazaScript(js, timeoutSec)
    If Left$(r, 6) = "EROARE" Then Err.Raise ERR_CONFIG, "Tichete", BrowserLogica.MesajEroareTichet(r)
    If Left$(r, 2) <> "OK" And r <> "NIMIC" Then
        Err.Raise ERR_CONFIG, "Tichete", "Raspuns neasteptat din pagina ServiceNow: " & Left$(r, 120)
    End If
    Rezultat = r
End Function

' Numele atasamentului fara caractere interzise in Windows.
Private Function NumeFisierSigur(ByVal s As String) As String
    Dim c As Variant

    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, CStr(c), "_")
    Next c
    s = Trim$(s)
    If Len(s) = 0 Then s = "formular_tichet.xlsx"
    NumeFisierSigur = s
End Function
