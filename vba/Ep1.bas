Attribute VB_Name = "Ep1"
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
'  Ep1 - facturile Spares din EP1 (v3.48), partea care cere Windows:
'  SAP (credit limit), Outlook (PDF-ul facturii), Excel (binder-ul final),
'  ServiceNow (atasarea PDF-urilor) si copia dosarului pe share.
'  Regulile pure: Ep1Logica. PDF-urile: scriptul Python (Binder.RuleazaPython).
' =====================================================================

Private Const OL_INBOX As Long = 6                  ' olFolderInbox
Private Const OL_MAIL As Long = 43                  ' olMail
Private Const EXPEDITOR As String = "VPSX Oms-prod*"
Private Const SUBIECT As String = "OMS Print-to-File Result*"
Private Const FILTRU_SUBIECT As String = "OMS Print-to-File Result%"   ' Items.Restrict (DASL like)
Private Const ATASAMENT As String = "ep1*.pdf"       ' comparat cu numele fisierului cu litere mici
Private Const MAX_MAILURI As Long = 50               ' cele mai noi mailuri din Inbox citite la fiecare cautare
Private Const ORE_INAPOI As Long = 24                ' mailuri mai vechi nu se citesc
Private Const PAUZA_MAIL_SEC As Long = 20            ' intre doua cautari in Inbox
Private Const ASTEAPTA_CREDIT_SEC As Long = 5        ' dupa ENTER la Item 1, inainte de verificare (cel mult, din v4.00)
Private Const CREDIT_ECRAN_NOU_MS As Long = 500      ' v4.00: alt ecran SAP neschimbat atat = ENTER-ul a trecut
Private Const FOAIE_FORMULAR As String = "Data"
Private Const CELULA_NUMAR As String = "G6"          ' Spares: sub "Account number on SAP" (rosu)
Private Const FOAIE_CHARGEABLE As String = "Sheet1"
Private Const CELULA_NUMAR_CHARGEABLE As String = "F6" ' Chargeable: caseta "Invoice Number:" (negru)
Private Const FOAIE_JACKR As String = "Invoice"
Private Const CELULA_NUMAR_JACKR As String = "C3"     ' JackR_EP1: langa "Invoice Number (finance only)" (negru)
Private Const DOSAR_ALEGE As Long = 4                ' msoFileDialogFolderPicker

' v3.100: verificarea EP1 dinainte de SAP (Python + pypdf, Outlook, dosarul) se face o singura data pe sesiune
Private mMediuOk As Boolean
Private mMediuOra As Date

' ---------------------------------------------------------------------
'  CREDIT_LIMIT: dupa ENTER la Item 1, daca ecranul cu titlul dat (de ex.
'  "Add Customer Item") ramane, SAP a avertizat "Credit limit is exceeded"
'  (suma neaprobata). Robotul NU apasa ENTER pe ecran (ar trece peste
'  avertizare): F3, iar in fereastra "Exit Editing" ENTER = Yes, pana la
'  SAP Easy Access. True = credit limit (tichetul il muta Flux).
' ---------------------------------------------------------------------
Public Function CreditLimit(ByVal titlu As String, ByVal pas As String) As Boolean
    Dim h As LongPtr, hp As LongPtr
    Dim clase As String, popup As String
    Dim i As Long
    Dim dupa As Double

    clase = Setari.Cfg("SapClase")
    popup = Setari.Cfg("PopupClase")
    dupa = AsteaptaRaspunsCredit(titlu, clase)          ' v4.00: nu mai sunt 5 s fixe
    ' SAP lent nu e credit limit: astept intai sa termine (ecranul nemiscat 1,5 s, cel mult 30 s)
    h = SapNavigare.AsteaptaFereastra(clase, titlu, 1, True, False, False, True)
    If h <> 0 Then SapNavigare.AsteaptaSchimbare h, 1500, 3000, 30
    If SapNavigare.AsteaptaFereastra(clase, titlu, 1, True, False, False, True) = 0 Then
        Jurnal.Scrie pas, "CREDIT_LIMIT: ecranul '" & titlu & "' a trecut (suma aprobata), dupa " & Format$(dupa, "0.0") & " s"
        Exit Function
    End If
    CreditLimit = True
    Jurnal.Scrie pas, "CREDIT_LIMIT: ecranul '" & titlu & "' a ramas dupa ENTER (credit limit): ies din tranzactie fara Save"
    For i = 1 To 6
        hp = SapNavigare.AsteaptaFereastra(popup, "Exit Editing", 1, True, False, True, True)
        If hp <> 0 Then
            Jurnal.Scrie pas, "Exit Editing -> Yes", "ENTER"
            Tastatura.ApasaTaste "ENTER", hp
        ElseIf SapNavigare.AsteaptaFereastra(clase, "SAP Easy Access", 1, True, False, False, True) <> 0 Then
            Jurnal.Scrie pas, "CREDIT_LIMIT: inapoi la SAP Easy Access, nimic salvat"
            Exit Function
        Else
            h = SapNavigare.AsteaptaFereastra(clase, "", 2, True, False, False, True)
            If h <> 0 Then
                Jurnal.Scrie pas, "inapoi", "F3"
                Tastatura.ApasaTaste "F3", h
            End If
        End If
        AsteaptaSecunde 1
    Next i
    If SapNavigare.AsteaptaFereastra(clase, "SAP Easy Access", 3, True, False, False, True) = 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "Credit limit: nu am ajuns inapoi la SAP Easy Access. Iesi de mana din tranzactie, fara Save."
    End If
End Function

' ---------------------------------------------------------------------
'  FACTURA_MAIL: dupa F.61, mailul "OMS Print-to-File Result" de la
'  "VPSX Oms-prod" cu PDF-ul facturii (EP1.<spool>...pdf). Se citesc cele
'  mai noi mailuri din Inbox (ultimele 24 de ore); un PDF se ia doar daca
'  Python gaseste in el numarul documentului (mailurile colegilor au alte
'  numere). Asteapta cel mult MailFacturaMin minute. -> <dosar>\<nr>.pdf.
'  Dupa factura: tabelul din celule la Spares sau captura tabelului la Intercompany_EP1.
'  v4.05: oSinguraData = o singura cautare, fara asteptare si fara eroare
'  ("" = mailul nu e inca); pana = limita asteptarii (tichetul amanat).
' ---------------------------------------------------------------------
Public Function FacturaDinMail(ByVal doc As String, ByVal dosar As String, _
                               ByVal caleFormular As String, ByVal pas As String, _
                               Optional ByVal oSinguraData As Boolean = False, Optional ByVal pana As Date = 0) As String
    Dim fso As Object, ol As Object, inbox As Object, lista As Object, m As Object, a As Object
    Dim dest As String, tmp As String, vazute As String, cheie As String, motiv As String, sursaErr As String
    Dim limita As Date, deLa As Date
    Dim i As Long, k As Long, nrMin As Long, nrErr As Long, cod As Long

    doc = Trim$(doc)
    If Len(doc) = 0 Or Not (doc Like String$(Len(doc), "#")) Then
        Err.Raise ERR_CONFIG, "Ep1", "FACTURA_MAIL: numarul documentului '" & Left$(doc, 40) & "' nu e un numar."
    End If
    If Len(dosar) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "FACTURA_MAIL: nu am dosarul tichetului (rulare fara tichet?)."
    nrMin = Ep1Logica.MinuteMailFactura(Setari.CfgOptional("MailFacturaMin", "10"))
    dest = dosar & "\" & doc & ".pdf"
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmp = fso.BuildPath(fso.GetSpecialFolder(2).Path, fso.GetTempName)
    fso.CreateFolder tmp
    limita = Now + TimeSerial(0, nrMin, 0)
    If pana > 0 Then limita = pana                      ' v4.05: tichet amanat: limita de la amanare
    vazute = ";"

    On Error GoTo Esec
    Set ol = CreateObject("Outlook.Application")
    Set inbox = ol.GetNamespace("MAPI").GetDefaultFolder(OL_INBOX)
    Do
        Interfata.Stare "Astept in Outlook mailul cu factura " & doc & " (cel mult " & nrMin & " min)..."
        deLa = Now - ORE_INAPOI / 24#
        ' doar mailurile OMS (subiectul), ca o reluare tarzie sa le gaseasca si cu Inbox-ul plin
        Set lista = inbox.Items.Restrict("@SQL=""urn:schemas:httpmail:subject"" like '" & FILTRU_SUBIECT & "'")
        lista.Sort "[ReceivedTime]", True
        For k = 1 To lista.Count
            If k > MAX_MAILURI Then Exit For
            Set m = lista.Item(k)
            If m.Class = OL_MAIL Then
                If m.ReceivedTime < deLa Then Exit For
                If LCase$(m.SenderName) Like LCase$(EXPEDITOR) And LCase$(m.Subject) Like LCase$(SUBIECT) Then
                    For i = 1 To m.Attachments.Count
                        Set a = m.Attachments.Item(i)
                        cheie = m.EntryID & "|" & i
                        If LCase$(a.FileName) Like ATASAMENT And InStr(vazute, ";" & cheie & ";") = 0 Then
                            vazute = vazute & cheie & ";"
                            a.SaveAsFile tmp & "\factura.pdf"
                            cod = Binder.RuleazaPython("verifica """ & tmp & "\factura.pdf"" " & doc)
                            If cod = 2 Then PdfNecitit doc, m.ReceivedTime, a.FileName, pas    ' v3.79: pypdf lipsa = oprire imediata
                            If cod = 0 Then
                                If Sabloane.EsteFacturaSimpla() And Not Sabloane.EsteIntercompany() Then
                                    PublicaFacturaSimpla dest, tmp, pas
                                Else
                                    AdaugaTabel caleFormular, dest, tmp, pas
                                End If
                                Jurnal.Scrie pas, "factura " & doc & " din mailul primit la " & Format$(m.ReceivedTime, "hh:nn") & _
                                                  " (" & a.FileName & ") -> " & dest
                                FacturaDinMail = dest
                                GoTo Curata
                            End If
                            Jurnal.Scrie pas, "mailul de la " & Format$(m.ReceivedTime, "hh:nn") & " (" & a.FileName & _
                                              ") nu e factura " & doc & ": caut mai departe"
                        End If
                    Next i
                End If
            End If
        Next k
        Set a = Nothing
        Set m = Nothing
        Set lista = Nothing
        If oSinguraData Then Exit Do                    ' v4.05: o singura cautare (lista de tichete merge mai departe)
        If Now >= limita Then Exit Do
        AsteaptaSecunde PAUZA_MAIL_SEC
    Loop
Curata:
    On Error Resume Next
    Set a = Nothing
    Set m = Nothing
    Set lista = Nothing
    Set inbox = Nothing
    Set ol = Nothing
    fso.DeleteFolder tmp, True
    On Error GoTo 0
    If nrErr = ERR_OPRIRE Or nrErr = ERR_CONFIG Then
        Err.Raise nrErr, sursaErr, motiv                ' Stop / Python lipsa: mesajul lor, neschimbat
    ElseIf nrErr <> 0 Then
        UitaMediu                                       ' v3.100: la tichetul urmator verific din nou Outlook
        Err.Raise ERR_CONFIG, "Ep1", "FACTURA_MAIL: Outlook nu a putut fi citit (Outlook clasic, deschis?): " & motiv
    End If
    If Len(FacturaDinMail) = 0 And Not oSinguraData Then
        ' ERR_CONFIG, nu ERR_TIMEOUT: nu e o fereastra SAP (fara "Invata diferenta")
        Err.Raise ERR_CONFIG, "Ep1", "In " & nrMin & " minute nu a venit in Inbox mailul cu factura " & doc & _
                  " (de la VPSX Oms-prod, ""OMS Print-to-File Result""). Factura e creata in SAP: reia cu Continua de la pasul FACTURA_MAIL."
    End If
    Tastatura.VerificaOprire
    Exit Function
Esec:
    nrErr = Err.Number
    motiv = Err.Description
    sursaErr = Err.Source
    Resume Curata                                       ' iesirea din handler: curatenia de mai sus chiar ignora erorile
End Function

' v3.79 (I3): Python nu a putut citi PDF-ul din mail (cod 2). Daca lipseste pypdf, nicio factura nu s-ar putea
' recunoaste: oprire imediata, nu dupa MailFacturaMin minute. Altfel (un PDF stricat, de ex. al unui coleg) caut mai departe.
Private Sub PdfNecitit(ByVal doc As String, ByVal primit As Date, ByVal numeFisier As String, ByVal pas As String)
    If Binder.RuleazaPython("mediu") = 3 Then
        Binder.UitaDependintele                           ' v3.93: urmatorul PORNESTE instaleaza din nou
        Err.Raise ERR_CONFIG, "Ep1", "FACTURA_MAIL: Python nu poate citi PDF-ul din mail (lipseste pypdf). Instaleaza pypdf " & _
                  "(vezi GHID, Binder: Python pe laptop), apoi reia cu Continua de la pasul FACTURA_MAIL. Factura " & doc & _
                  " e creata in SAP."
    End If
    Jurnal.Scrie pas, "mailul de la " & Format$(primit, "hh:nn") & " (" & numeFisier & "): PDF-ul nu s-a putut citi (stricat?); caut mai departe"
End Sub

' v3.100: Python sau Outlook s-au dovedit lipsa dupa verificare: la tichetul urmator VerificaMediu verifica din nou.
Public Sub UitaMediu()
    mMediuOk = False
End Sub

' v3.79 (I5): inainte de binder si de SAP, la tichetele EP1 (Spares, Chargeable, JackR_EP1): Python cu pypdf (binder,
' FACTURA_MAIL), Outlook clasic (mailul cu factura) si dosarul tichetelor. Lipsa unuia = oprire inainte de SAP.
' Dosarul de pe share doar se verifica (o copie nereusita nu opreste nimic, e dupa inchiderea tichetului).
' v3.100: o singura data pe sesiune (dura ~10 s la fiecare tichet); o oprire la verificare nu o marcheaza facuta.
Public Sub VerificaMediu(ByVal pas As String)
    Dim cod As Long
    Dim motiv As String, dosar As String, share As String, nota As String

    If mMediuOk Then
        Jurnal.Scrie pas, "VERIFICARE EP1 inainte de SAP: facuta la " & Format$(mMediuOra, "hh:nn") & _
                     " in sesiunea asta (Python + pypdf, Outlook, dosarul tichetelor); nu o repet"
        Exit Sub
    End If
    Interfata.Stare "EP1: verific Python, Outlook si dosarul tichetelor inainte de SAP..."
    cod = Binder.RuleazaPython("mediu")                   ' py lipsa -> ERR_CONFIG din RuleazaPython
    If cod = 3 Then
        Binder.UitaDependintele                           ' v3.93: urmatorul PORNESTE instaleaza din nou
        Err.Raise ERR_CONFIG, "Ep1", "Inainte de SAP: Python nu are pypdf (binder-ul si PDF-ul facturii nu s-ar putea face). " & _
                  "Instaleaza pypdf si extract-msg (vezi GHID, Binder: Python pe laptop). Tichetul nu a intrat in SAP."
    ElseIf cod <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "Inainte de SAP: Python (py) nu porneste corect (cod " & cod & "). Tichetul nu a intrat in SAP."
    End If
    On Error GoTo FaraOutlook
    motiv = CreateObject("Outlook.Application").GetNamespace("MAPI").GetDefaultFolder(OL_INBOX).Name
    On Error GoTo FaraDosar
    dosar = Binder.DosarSpares()
    Binder.FaDosar dosar
    If Not CreateObject("Scripting.FileSystemObject").FolderExists(dosar) Then Err.Raise ERR_CONFIG, "Ep1", "dosarul nu exista"
    On Error GoTo 0
    share = DosarShareTichet()
    If Len(share) > 0 Then
        On Error Resume Next
        If Not CreateObject("Scripting.FileSystemObject").FolderExists(share) Then nota = " | ATENTIE: dosarul de pe share nu se vede acum (copia de la final poate esua)"
        On Error GoTo 0
    End If
    mMediuOk = True
    mMediuOra = Now
    Jurnal.Scrie pas, "VERIFICARE EP1 inainte de SAP: Python + pypdf OK, Outlook OK (" & motiv & "), dosarul tichetelor OK" & nota & _
                 " (o singura data pe sesiune)"
    Exit Sub
FaraOutlook:
    motiv = Err.Description
    On Error GoTo 0
    Err.Raise ERR_CONFIG, "Ep1", "Inainte de SAP: Outlook clasic nu se poate deschide (" & motiv & "). PDF-ul facturii vine " & _
              "prin Outlook: porneste Outlook clasic si reia. Tichetul nu a intrat in SAP."
FaraDosar:
    motiv = Err.Description
    On Error GoTo 0
    Err.Raise ERR_CONFIG, "Ep1", "Inainte de SAP: nu pot folosi dosarul tichetelor " & dosar & " (" & motiv & "). Alege-l din " & _
              "Panou > ... > Dosar 3rdPartyHCGB. Tichetul nu a intrat in SAP."
End Sub

' ---------------------------------------------------------------------
'  BINDER_FINAL: numarul documentului pe formular (Spares: G6 rosu;
'  Chargeable: F6 negru; JackR_EP1: C3 negru, doar foaia completata), pagina formularului retiparita si pusa de Python
'  in locul primei pagini din Binder1.pdf -> <dosar>\<nr>_<tichet>.pdf.
' ---------------------------------------------------------------------
Public Sub BinderFinal(ByVal doc As String, ByVal tichet As String, ByVal dosar As String, _
                       ByVal caleFormular As String, ByVal pas As String)
    Dim fso As Object
    Dim nume As String, pagina As String, caleBinder As String, foaie As String, cel As String
    Dim culoare As Long
    Dim adauga As Boolean

    nume = Ep1Logica.NumeBinderFinal(doc, tichet)
    If Len(nume) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: nu am numarul documentului."
    If Len(dosar) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: nu am dosarul tichetului (rulare fara tichet?)."
    Set fso = CreateObject("Scripting.FileSystemObject")
    caleBinder = dosar & "\Binder1.pdf"
    If Not fso.FileExists(caleBinder) Then
        If fso.FileExists(dosar & "\" & nume) Then
            Jurnal.Scrie pas, "BINDER: " & nume & " exista deja (fara Binder1.pdf): il las asa"
            Exit Sub
        End If
        ' binder oprit (BinderSpares = NU) sau nereusit: factura e creata, rularea merge mai departe
        Jurnal.Scrie pas, "BINDER: lipseste Binder1.pdf in " & dosar & ": binder-ul final nu se face (fa-l de mana)"
        Exit Sub
    End If
    If Sabloane.EsteCererePdf() Then
        pagina = caleFormular                      ' Binder1.pdf incepe cu scanul original complet
    ElseIf Sabloane.EsteIntercompany() Then
        ' v3.85: HC Central Charge: C3 are deja textul formularului; numarul facturii in dreapta lui
        foaie = Sabloane.FoaieCurenta()
        If Len(foaie) = 0 Then foaie = FOAIE_JACKR
        cel = Sabloane.AdresaCamp("Invoice Number")
        If Len(cel) = 0 Then cel = CELULA_NUMAR_JACKR
        culoare = vbBlack
        adauga = True
    ElseIf Sabloane.EsteJackR() Or Sabloane.EsteContractsTeam() Then
        ' v3.73: VO Invoice Request Form, numarul in C3 ("Invoice Number (finance only)") pe foaia Invoice (v3.96: si
        ' la ContractsTeam_EP1)
        foaie = Sabloane.FoaieCurenta()
        If Len(foaie) = 0 Then foaie = FOAIE_JACKR
        cel = Sabloane.AdresaCamp("Invoice Number")
        If Len(cel) = 0 Then cel = CELULA_NUMAR_JACKR
        culoare = vbBlack
    ElseIf Sabloane.EsteChargeable() Then
        foaie = Sabloane.FoaieCurenta()
        If Len(foaie) = 0 Then foaie = FOAIE_CHARGEABLE
        cel = Sabloane.AdresaCamp("Invoice Number")
        If Len(cel) = 0 Then cel = CELULA_NUMAR_CHARGEABLE
        culoare = vbBlack
    Else
        foaie = FOAIE_FORMULAR
        cel = CELULA_NUMAR
        culoare = vbRed
    End If
    Interfata.Stare "Binder final: factura " & doc & "..."
    If Len(pagina) = 0 Then
        Binder.FaDosar Environ$("TEMP") & "\RobotSAP factura"
        pagina = Environ$("TEMP") & "\RobotSAP factura\formular_" & doc & ".pdf"
        Binder.FormularInPdf caleFormular, pagina, foaie, cel, doc, culoare, adauga
    End If
    If Binder.RuleazaPython("final """ & caleBinder & """ """ & pagina & """ """ & dosar & "\" & nume & """") <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: Python nu a putut pune pagina formularului in Binder1.pdf (Binder1.pdf a ramas)."
    End If
    On Error Resume Next
    If Len(cel) > 0 Then fso.DeleteFile pagina, True
    On Error GoTo 0
    Jurnal.Scrie pas, "BINDER: " & dosar & "\" & nume & IIf(Len(cel) > 0, " (numarul " & doc & " in " & cel & ")", " (cererea PDF originala)")
End Sub

' La inchiderea tichetului Spares: factura si binder-ul final atasate la tichet (inainte de Propose Solution).
' v3.85: doc poate fi o lista de facturi (intercompany cu mai multe formulare): fiecare <nr>.pdf, apoi binder-ul
' <prima factura>_<tichet>.pdf.
Public Sub AtaseazaPdfuri(ByVal sysId As String, ByVal tichet As String, ByVal doc As String, ByVal dosar As String, _
                          ByVal pas As String)
    Dim fso As Object
    Dim facturi() As String, nume() As String, cai() As String
    Dim prezente() As Boolean
    Dim i As Long, n As Long

    If Len(dosar) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "Lipseste dosarul tichetului " & tichet
    Set fso = CreateObject("Scripting.FileSystemObject")
    facturi = Split(BrowserLogica.FacturiPeRanduri(doc), vbLf)
    ReDim nume(0 To UBound(facturi) + 1)
    For i = 0 To UBound(facturi)
        If Len(Trim$(facturi(i))) > 0 Then
            nume(n) = Trim$(facturi(i)) & ".pdf"
            n = n + 1
        End If
    Next i
    If n = 0 Then Err.Raise ERR_CONFIG, "Ep1", "Nu am numarul facturii pentru PDF-urile tichetului " & tichet
    nume(n) = Ep1Logica.NumeBinderFinal(Left$(nume(0), Len(nume(0)) - 4), tichet)
    ReDim cai(0 To n)
    ReDim prezente(0 To n)
    For i = 0 To n
        cai(i) = fso.BuildPath(dosar, nume(i))
        If Not fso.FileExists(cai(i)) Then Err.Raise ERR_CONFIG, "Ep1", "Lipseste PDF-ul obligatoriu: " & cai(i)
        If fso.GetFile(cai(i)).Size = 0 Then Err.Raise ERR_CONFIG, "Ep1", "PDF gol: " & cai(i)
        prezente(i) = Tichete.AtasamentIdentic(sysId, cai(i))
    Next i
    For i = 0 To n
        If Not prezente(i) Then
            Interfata.Stare "Tichete: atasez " & nume(i) & "..."
            Tichete.AtaseazaFisier sysId, cai(i)
        Else
            Jurnal.Scrie pas, nume(i) & " exista deja pe tichet, cu acelasi continut"
        End If
    Next i
End Sub

' ---------------------------------------------------------------------
'  BINDER_FINAL la un tichet intercompany cu mai multe formulare (v3.85): fiecare formular cu factura lui in C3 (in
'  dreapta textului de acolo), tiparit ca in binder; paginile lor, in ordinea formularelor din binder (numele
'  atasamentului cu litere mici, ca binder_spares.py), puse de Python in locul primelor pagini din Binder1.pdf ->
'  <factura formularului principal>_<tichet>.pdf.
' ---------------------------------------------------------------------
Public Sub BinderFinalIc(cai() As String, nume() As String, facturi() As String, ByVal n As Long, _
                         ByVal primaFactura As String, ByVal tichet As String, ByVal dosar As String, ByVal pas As String)
    Dim fso As Object
    Dim numeBinder As String, caleBinder As String, tmp As String, pagini As String, lista As String, rez As String
    Dim ordine() As Long
    Dim i As Long, j As Long, t As Long

    numeBinder = Ep1Logica.NumeBinderFinal(primaFactura, tichet)
    If Len(numeBinder) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: nu am numarul documentului."
    If Len(dosar) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: nu am dosarul tichetului (rulare fara tichet?)."
    For i = 1 To n
        If Len(facturi(i)) = 0 Then Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: formularul " & nume(i) & " nu are factura."
    Next i
    Set fso = CreateObject("Scripting.FileSystemObject")
    caleBinder = dosar & "\Binder1.pdf"
    If Not fso.FileExists(caleBinder) Then
        If fso.FileExists(dosar & "\" & numeBinder) Then
            Jurnal.Scrie pas, "BINDER: " & numeBinder & " exista deja (fara Binder1.pdf): il las asa"
            Exit Sub
        End If
        Jurnal.Scrie pas, "BINDER: lipseste Binder1.pdf in " & dosar & ": binder-ul final nu se face (fa-l de mana)"
        Exit Sub
    End If
    ' ordinea din binder: numele atasamentelor cu litere mici (binder_spares.py: sorted(key=str.lower))
    ReDim ordine(1 To n)
    For i = 1 To n
        ordine(i) = i
    Next i
    For i = 2 To n
        j = i
        Do While j > 1
            If StrComp(LCase$(nume(ordine(j - 1))), LCase$(nume(ordine(j))), vbBinaryCompare) <= 0 Then Exit Do
            t = ordine(j): ordine(j) = ordine(j - 1): ordine(j - 1) = t
            j = j - 1
        Loop
    Next i
    Binder.FaDosar Environ$("TEMP") & "\RobotSAP factura"
    tmp = Environ$("TEMP") & "\RobotSAP factura\"
    For i = 1 To n
        j = ordine(i)
        Interfata.Stare "Binder final: formularul " & i & "/" & n & " cu numarul " & facturi(j) & "..."
        Binder.FormularInPdf cai(j), tmp & "formular_" & facturi(j) & ".pdf", FOAIE_JACKR, CELULA_NUMAR_JACKR, facturi(j), vbBlack, True
        lista = lista & " """ & tmp & "formular_" & facturi(j) & ".pdf"""
        rez = rez & IIf(Len(rez) > 0, ", ", "") & nume(j) & " = " & facturi(j)
    Next i
    pagini = tmp & "formulare_" & primaFactura & ".pdf"
    If Binder.RuleazaPython("uneste """ & pagini & """" & lista) <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: Python nu a putut uni paginile formularelor (Binder1.pdf a ramas)."
    End If
    If Binder.RuleazaPython("final """ & caleBinder & """ """ & pagini & """ """ & dosar & "\" & numeBinder & """") <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "BINDER_FINAL: Python nu a putut pune paginile formularelor in Binder1.pdf (Binder1.pdf a ramas)."
    End If
    On Error Resume Next
    fso.DeleteFile pagini, True
    For i = 1 To n
        fso.DeleteFile tmp & "formular_" & facturi(i) & ".pdf", True
    Next i
    On Error GoTo 0
    Jurnal.Scrie pas, "BINDER: " & dosar & "\" & numeBinder & " (" & n & " formulare, fiecare cu factura lui in C3: " & rez & ")"
End Sub

' Intercompany_EP1 are TVA 0% si foloseste 30_FACTURI+REQUESTS, langa 80_3rd Party invoices.
Private Function DosarShareTichet() As String
    Dim share As String

    share = Setari.CfgPentruProfil("DosarShare3rdPartyHCGB", Binder.SISTEM_SPARES, "")
    If Len(share) = 0 Then share = Setari.CfgPentruProfil("DosarShareSpares", Binder.SISTEM_SPARES, "")
    If Sabloane.EsteIntercompany() Then share = Ep1Logica.DosarShareIntercompany(share)
    DosarShareTichet = share
End Function

' Dupa inchidere: copiaza dosarul tichetului in radacina lui de pe share, in <an>\<LL. Luna>\ (create daca lipsesc;
' fisierele cu acelasi nume inlocuite). Daca destinatia lipseste sau copia esueaza, ii scrie utilizatorului in Log.
Public Sub CopiazaPeShare(ByVal dosar As String, ByVal pas As String)
    Dim share As String, tinta As String

    share = DosarShareTichet()
    If Len(share) = 0 Then
        If Sabloane.EsteIntercompany() Then
            Jurnal.Scrie pas, "BINDER: Dosar share 3rdPartyHCGB nu indica 80_3rd Party invoices: nu pot determina destinatia " & _
                              "30_FACTURI+REQUESTS pentru Intercompany. Dosarul tichetului NU s-a copiat pe share."
        Else
            Jurnal.Scrie pas, "BINDER: Dosar share 3rdPartyHCGB nu e ales (Panou > ... > Dosar share 3rdPartyHCGB...): dosarul tichetului NU s-a copiat pe share"
        End If
        Exit Sub
    End If
    If Len(dosar) = 0 Then Exit Sub
    On Error GoTo Esec
    If Right$(share, 1) = "\" Then share = Left$(share, Len(share) - 1)
    tinta = share & "\" & Ep1Logica.SubdosarShare(Date)
    Interfata.Stare "Copiez dosarul tichetului pe share..."
    Binder.FaDosar tinta
    tinta = tinta & "\" & Mid$(dosar, InStrRev(dosar, "\") + 1)
    CreateObject("Scripting.FileSystemObject").CopyFolder dosar, tinta, True
    Jurnal.Scrie pas, "BINDER: dosarul copiat pe share: " & tinta
    Exit Sub
Esec:
    Jurnal.Scrie pas, "BINDER: dosarul NU s-a copiat pe share (" & share & "): " & Err.Description & ". Copiaza-l de mana."
End Sub

' Meniul Panoului: "Dosar share 3rdPartyHCGB..." - dosarul echipei unde se copiaza dosarele tichetelor (Config DosarShare3rdPartyHCGB).
Public Sub AlegeDosarShare()
    Dim fd As Object
    Dim existent As String

    If Flux.InRulare Then Exit Sub
    On Error GoTo Eroare
    Set fd = Application.FileDialog(DOSAR_ALEGE)
    fd.Title = "Dosarul echipei pentru tichetele 3rd Party HCGB (se adauga anul si luna)"
    existent = Setari.CfgPentruProfil("DosarShare3rdPartyHCGB", Binder.SISTEM_SPARES, "")
    If Len(existent) = 0 Then existent = Setari.CfgPentruProfil("DosarShareSpares", Binder.SISTEM_SPARES, "")
    If Len(existent) > 0 Then fd.InitialFileName = existent & "\"
    If fd.Show = -1 Then
        Setari.CfgSetPentruProfil "DosarShare3rdPartyHCGB", Binder.SISTEM_SPARES, fd.SelectedItems(1)
        MsgBox "Dupa inchiderea tichetului, dosarul lui se copiaza in:" & vbCrLf & fd.SelectedItems(1) & "\" & _
               Ep1Logica.SubdosarShare(Date), vbInformation, "Robot SAP"
    End If
    Exit Sub
Eroare:
    MsgBox "Nu pot alege dosarul: " & Err.Description, vbExclamation, "Robot SAP"
End Sub

' ---------------------------------------------------------------------
'  Interne
' ---------------------------------------------------------------------
' Tabelul tiparit din formular (Spares / Intercompany_EP1), pus de Python dupa factura in <nr>.pdf.
' Destinatia este inlocuita de Python numai dupa scrierea PDF-ului complet.
Private Sub AdaugaTabel(ByVal caleFormular As String, ByVal dest As String, ByVal tmp As String, ByVal pas As String)
    Dim anexa As String

    If Sabloane.EsteIntercompany() Then
        anexa = "captura tabelului intercompany"
        Interfata.Stare "Factura: adaug " & anexa & "..."
        Binder.CapturaIntercompanyInPdf caleFormular, tmp & "\tabel.pdf", Sabloane.FoaieCurenta(), _
                                        Sabloane.AdresaCamp("Text Description [1]")
    Else
        anexa = "tabelul de produse"
        Interfata.Stare "Factura: adaug " & anexa & "..."
        Binder.TabelInPdf caleFormular, tmp & "\tabel.pdf", FOAIE_FORMULAR
    End If
    If Binder.RuleazaPython("uneste """ & dest & """ """ & tmp & "\factura.pdf"" """ & tmp & "\tabel.pdf""") <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "Python nu a putut uni factura cu " & anexa
    End If
    StergeFisier tmp & "\tabel.pdf"
    Jurnal.Scrie pas, "factura + " & anexa & " in " & dest
End Sub

' Chargeable / JackR_EP1 (fara tabel de produse): publica PDF-ul din Outlook atomic prin Python (os.replace, >=1 pagina).
Private Sub PublicaFacturaSimpla(ByVal dest As String, ByVal tmp As String, ByVal pas As String)
    If Binder.RuleazaPython("uneste """ & dest & """ """ & tmp & "\factura.pdf""") <> 0 Then
        Err.Raise ERR_CONFIG, "Ep1", "Python nu a putut salva factura PDF"
    End If
    Jurnal.Scrie pas, "factura (fara tabel de produse) in " & dest
End Sub

Private Sub StergeFisier(ByVal cale As String)
    Dim fso As Object

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(cale) Then fso.DeleteFile cale, True
End Sub

' Pauza care vede butonul Stop.
' v4.00: dupa ENTER la Item 1, in loc de ASTEAPTA_CREDIT_SEC secunde fixe: gata mai devreme cand in fata e alt ecran
' SAP (fara titlul pasului) care a stat neschimbat CREDIT_ECRAN_NOU_MS. Cat ecranul ramane (credit limit sau SAP lent),
' asteapta tot ASTEAPTA_CREDIT_SEC, ca pana acum; verificarea de dupa decide la fel. -> secundele asteptate.
Private Function AsteaptaRaspunsCredit(ByVal titlu As String, ByVal clase As String) As Double
    Dim t0 As Double, tAlt As Double
    Dim h As LongPtr
    Dim titluAlt As String, t As String

    t0 = Cronometru()
    Do While Cronometru() - t0 < ASTEAPTA_CREDIT_SEC
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 100
        h = GetForegroundWindow()                 ' fara lista de istoric: dupa ENTER nu e deschisa
        t = ""
        If h <> 0 Then
            If Potriveste(ClasaFereastra(h), clase, True) Then t = TitluFereastra(h)
        End If
        If Len(t) = 0 Or Potriveste(t, titlu, False) Then
            titluAlt = ""                               ' tot ecranul pasului (sau nu e SAP in fata)
        ElseIf t <> titluAlt Then
            titluAlt = t
            tAlt = Cronometru()
        ElseIf (Cronometru() - tAlt) * 1000# >= CREDIT_ECRAN_NOU_MS Then
            Exit Do
        End If
    Loop
    AsteaptaRaspunsCredit = Cronometru() - t0
End Function

Private Sub AsteaptaSecunde(ByVal secunde As Long)
    Dim t0 As Double

    t0 = Cronometru()
    Do While Cronometru() - t0 < secunde
        Tastatura.VerificaOprire
        PompaMesaje
        Sleep 100
    Loop
End Sub
