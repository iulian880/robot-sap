Attribute VB_Name = "Sabloane"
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
'  Sabloane - formularele de intrare invatate (de ex. PPT Manual).
'
'  "Invata sablonul" citeste formularul ales, gaseste singur etichetele
'  (textele fixe) si campurile (celulele completate sau de completat) si
'  le scrie in foaia Sabloane. Din acel moment:
'   - un fisier cu acelasi format e recunoscut singur, iar robotul trece
'     pe sistemul (pasii) formularului;
'   - pasii pot scrie valori din formular: {F:camp} sau {F:camp|forma}
'     (de ex. {F:Menge [1]}, {F:Preis pro ME [1]|0,00});
'   - un fisier care seamana cu formularul, dar difera (alt cod, randuri
'     mutate, etichete noi) e oprit cu un avertisment, pana il inveti;
'   - "Invata sistem nou" leaga singur textele tastate in SAP de campuri.
'  Logica (ce e eticheta, numele campurilor, formatul) e in SablonLogica.
'
'  Foaia Sabloane (capul de tabel pe randul 6), un rand pe:
'   SABLON    formularul: foaia principala, sistemul cu pasii lui
'   CAMP      o valoare din formular: celula, numele folosit in pasi
'   ETICHETA  un text fix, dupa care se recunoaste formularul
' =====================================================================

Public Const FOAIE_SABLOANE As String = "Sabloane"
Public Const RAND_CAP_SAB As Long = 6
Public Const SB_SABLON As Long = 1
Public Const SB_TIP As Long = 2
Public Const SB_FOAIE As Long = 3
Public Const SB_CELULA As Long = 4
Public Const SB_NUME As Long = 5
Public Const SB_EXEMPLU As Long = 6
Public Const SB_SISTEM As Long = 7
Public Const SB_OBS As Long = 8
Public Const SB_NR_COL As Long = 8

Public Const TIP_SABLON As String = "SABLON"
Public Const TIP_CAMP As String = "CAMP"
Public Const TIP_ETICHETA As String = "ETICHETA"

' PT (v4.07): Sold-To din formular, aceleasi variante ca pasul 14 din Pasi_PT
' PT (v4.08): Kundesitz (G12) in PPT, PPT_EN si PPT_PTDE; Inland = SCB Ind. gri in SAP
Private Const CAMP_KUNDESITZ As String = "Kundesitz (Inland/Ausland)"
Private Const CLIENT_PT As String = "{F:AG-Nr}||{F:Kunde|PARANTEZE}||{F:Auftraggeber (AG)|PARANTEZE}"
Private Const MAX_OCTETI As Long = 8388608      ' fisierele mai mari nu se deschid pentru verificare
Private Const MAX_RANDURI As Long = 1000      ' recunoasterea: Spares cu tabel lung are subsolul pe la randul 350 (v3.49)
Private Const MAX_COLOANE As Long = 60
Private Const MAX_RANDURI_INVATARE As Long = 200
Private Const MAX_COLOANE_INVATARE As Long = 40
Private Const XL_VALIDARI As Long = -4174       ' xlCellTypeAllValidation
Private Const XL_VIZIBILA As Long = -1          ' xlSheetVisible

' ultima recunoastere (pentru acelasi fisier, nemodificat, nu se mai deschide)
Private mCheie As String
Private mCale As String
Private mStare As String
Private mSablon As String
Private mSistem As String
Private mFoaie As String
Private mDiferente As String
Private mMotiv As String
Private mNrCamp As Long
Private mCampNume() As String
Private mCampAdr() As String
Private mCampVal() As Variant
Private mCampText() As String
Private mFoaieV As Variant          ' valorile foii formularului recunoscut (pentru {F:L35})
Private mFoaieNR As Long
Private mFoaieNC As Long
Private mNrPozitiiPt As Long
Private mPozitieCentruPtDiferit As Long
Private mProblemaJackR As String     ' JackR_EP1 (v3.73): foaia Credit completata -> oprire inainte de SAP
Private mRandDescriereIc As String   ' Intercompany_EP1 (v3.85): randul din Description-ul tichetului (corespondenta)
Private mPoLipsaPtAcceptat As Boolean ' PT (v3.95): formular fara PO acceptat la avertisment (Purch. Order No. gol)
Private mScbGriPt As Boolean          ' PT (v4.12): SCB Ind. gri in SAP la comanda curenta (vazut la rulare)
Private mInFundal As Boolean         ' v4.04: recunoastere pentru SENTRY: registrul tau activ ramane activ
Private mActivFundal As Workbook     ' v4.04: registrul activ dinaintea recunoasterii pentru SENTRY

' =====================================================================
'  Recunoasterea
' =====================================================================

' REC_DA (formular invatat), REC_VARIANTA (seamana, dar difera) sau REC_NU.
' Rezultatul se tine minte pana se schimba fisierul (data, marimea).
' v4.04 (SENTRY, pregatirea din timp): ca Recunoaste, dar registrul la care lucrezi ramane cel activ (nu Robot SAP).
Public Function RecunoasteInFundal(ByVal cale As String) As String
    Dim nrErr As Long, sursa As String, descr As String

    On Error Resume Next
    Set mActivFundal = Application.ActiveWorkbook
    On Error GoTo Esec
    mInFundal = True
    RecunoasteInFundal = Recunoaste(cale, True)
    mInFundal = False
    Set mActivFundal = Nothing
    Exit Function
Esec:
    nrErr = Err.Number: sursa = Err.Source: descr = Err.Description
    mInFundal = False
    Set mActivFundal = Nothing
    Err.Raise nrErr, sursa, descr
End Function

Public Function Recunoaste(ByVal cale As String, Optional ByVal forteaza As Boolean = False) As String
    Dim D As Variant, n As Long
    Dim cheie As String, ext As String
    Dim wb As Workbook
    Dim alMeu As Boolean
    Dim nrErr As Long, descr As String

    cheie = CheieFisier(cale)
    If Not forteaza And Len(mCheie) > 0 And cheie = mCheie Then
        Recunoaste = mStare
        Exit Function
    End If
    ' cat ruleaza robotul, valorile formularului rularii nu se ating (Panou poate cere alt fisier)
    If Flux.InRulare And Not forteaza And Len(mCale) > 0 And StrComp(cale, mCale, vbTextCompare) <> 0 Then
        Recunoaste = SablonLogica.REC_NU
        Exit Function
    End If
    Reseteaza
    mCheie = cheie
    mCale = cale
    Recunoaste = mStare
    If Len(cale) = 0 Or Len(cheie) = 0 Then Exit Function
    If Not Setari.CfgBoolOptional("RecunoasteFormulare", True) Then
        mMotiv = "recunoasterea formularelor e oprita (Config: RecunoasteFormulare = NU)"
        Exit Function
    End If
    ext = LCase$(Mid$(cale, InStrRev(cale, ".") + 1))
    If FileLen(cale) > MAX_OCTETI Then
        mMotiv = "fisier prea mare pentru verificarea formularului"
        Exit Function
    End If
    If ext = "pdf" Then
        On Error GoTo Eroare
        RecunoasteCererePdf cale
        Recunoaste = mStare
        Exit Function
    End If
    If Not CitesteDefinitii(D, n) Then
        mMotiv = "in acest fisier Robot SAP nu e invatat niciun formular (lipseste foaia Sabloane). Daca l-ai invatat " & _
                 "in versiunea veche, apasa Importa din versiunea veche (foaia Config), sau invata-l aici cu ""Sablon fisier"""
        Exit Function
    End If
    If NumarSabloane(D, n) = 0 Then
        mMotiv = "in acest fisier Robot SAP nu e invatat niciun formular (foaia Sabloane e goala). Daca l-ai invatat " & _
                 "in versiunea veche, apasa Importa din versiunea veche (foaia Config), sau invata-l aici cu ""Sablon fisier"""
        Exit Function
    End If

    If ext <> "xlsx" And ext <> "xlsm" And ext <> "xls" And ext <> "xlsb" Then
        mMotiv = "nu e un fisier Excel (." & ext & ")"
        Exit Function
    End If

    On Error GoTo Eroare
    Set wb = DeschideRegistru(cale, alMeu)
    CautaSablon wb, D, n
    If alMeu Then InchideRegistru wb
    If mStare = SablonLogica.REC_NU Then mMotiv = "nu seamana cu niciun formular invatat (" & NumeSabloane(D, n) & ")"
    Recunoaste = mStare
    Exit Function

Eroare:
    nrErr = Err.Number: descr = Err.Description
    If alMeu Then InchideRegistru wb
    mStare = SablonLogica.REC_NU
    mMotiv = "nu am putut citi fisierul: " & descr
    Recunoaste = mStare
    If nrErr = ERR_OPRIRE Then Err.Raise ERR_OPRIRE, "Sabloane", descr   ' v3.94: OPRESTE in timpul OCR-ului opreste rularea
End Function

Private Sub RecunoasteCererePdf(ByVal cale As String)
    Dim valori() As String
    Dim campuri As Variant
    Dim i As Long

    valori = Split(Binder.CampuriCererePdf(cale), vbTab)
    campuri = Array("Customer Number", "General Ledger Code", "Cost Centre", "Currency", "Net", "VAT", "Gross", _
                    "Contact Name at Company", "Text Description")
    If UBound(valori) <> UBound(campuri) Then Err.Raise ERR_CONFIG, "Sabloane", "OCR: numar incorect de campuri."
    mNrCamp = UBound(campuri) + 1
    ReDim mCampNume(1 To mNrCamp)
    ReDim mCampAdr(1 To mNrCamp)
    ReDim mCampVal(1 To mNrCamp)
    ReDim mCampText(1 To mNrCamp)
    For i = 1 To mNrCamp
        mCampNume(i) = CStr(campuri(i - 1))
        PuneCamp i, valori(i - 1), "PDF, pagina 1"
        If i >= 5 And i <= 7 Then PuneNumar i, Val(valori(i - 1))
    Next i
    mSablon = Binder.SABLON_CERERE_PDF
    mSistem = Binder.SISTEM_SPARES
    mFoaie = "pagina 1"
    mStare = SablonLogica.REC_DA
End Sub

Public Function StareCurenta() As String
    StareCurenta = mStare
End Function

Public Function SablonCurent() As String
    SablonCurent = mSablon
End Function

Public Function SistemCurent() As String
    SistemCurent = mSistem
End Function

' De ce ultimul fisier verificat nu e un formular invatat ("" daca e).
Public Function MotivNerecunoscut() As String
    MotivNerecunoscut = mMotiv
End Function

Public Function NrPozitiiPt() As Long
    NrPozitiiPt = mNrPozitiiPt
End Function

Public Function FoaieCurenta() As String
    FoaieCurenta = mFoaie
End Function

Public Function EsteChargeable() As Boolean
    EsteChargeable = (StrComp(mSablon, Binder.SABLON_CHARGEABLE, vbTextCompare) = 0)
End Function

' JackR_EP1 (v3.73): VO Invoice Request Form (foile Invoice / Credit).
Public Function EsteJackR() As Boolean
    EsteJackR = (StrComp(mSablon, Binder.SABLON_JACKR, vbTextCompare) = 0)
End Function

' ContractsTeam_EP1 (v3.96): VO Invoice Request Form al echipei Contracts Team (DCS for Boilers installed in UK / ROI).
Public Function EsteContractsTeam() As Boolean
    EsteContractsTeam = (StrComp(mSablon, Binder.SABLON_CONTRACTS, vbTextCompare) = 0)
End Function

' Intercompany_EP1 (v3.85): HC Central Charge, VO Invoice Request Form fara TVA (suma in Amount).
Public Function EsteIntercompany() As Boolean
    EsteIntercompany = (StrComp(mSablon, Binder.SABLON_INTERCOMPANY, vbTextCompare) = 0)
End Function

Public Function EsteCererePdf() As Boolean
    EsteCererePdf = (StrComp(mSablon, Binder.SABLON_CERERE_PDF, vbTextCompare) = 0)
End Function

' Factura EP1 fara tabel de produse in celule (Spares are tabelul tiparit din Excel).
Public Function EsteFacturaSimpla() As Boolean
    EsteFacturaSimpla = EsteChargeable() Or EsteJackR() Or EsteIntercompany() Or EsteContractsTeam() Or EsteCererePdf()
End Function

' Intercompany_EP1 (v3.85): clientul cerut utilizatorului (lipsea din Description si din C8).
Public Sub SeteazaClientIntercompany(ByVal client As String)
    Dim i As Long

    i = IndexCamp("Customer Number")
    If i > 0 Then PuneCamp i, Trim$(client), mCampAdr(i)
End Sub

' Intercompany_EP1 (v3.85): datele din Description-ul tichetului: PO-ul (fara prefix), randul intreg (pentru
' corespondenta) si clientul (Customer Number; gol = ramane cel din formular).
Public Sub SeteazaIntercompany(ByVal po As String, ByVal rand As String, ByVal client As String)
    Dim i As Long

    mRandDescriereIc = Trim$(rand)
    i = IndexCamp("Purchase Order Number")
    If i > 0 Then PuneCamp i, Trim$(po), mCampAdr(i)
    If Len(Trim$(client)) > 0 Then
        i = IndexCamp("Customer Number")
        If i > 0 Then PuneCamp i, Trim$(client), mCampAdr(i)
    End If
End Sub

Public Function AdresaCamp(ByVal camp As String) As String
    Dim i As Long

    i = IndexCamp(camp)
    If i > 0 Then AdresaCamp = mCampAdr(i)
End Function

Public Function TextCampFormular(ByVal camp As String) As String
    TextCampFormular = TextCamp(camp)
End Function

Public Sub SeteazaPoChargeable(ByVal po As String)
    Dim i As Long

    i = IndexCamp("Purchase Order Number")
    If i > 0 Then PuneCamp i, po, mCampAdr(i)
End Sub

' ContractsTeam_EP1 (v3.97): contul din Description-ul tichetului cand Account Number (C8) nu are numar.
Public Sub SeteazaClient(ByVal client As String)
    Dim i As Long

    If Len(Trim$(client)) = 0 Then Exit Sub
    i = IndexCamp("Customer Number")
    If i > 0 Then PuneCamp i, Trim$(client), mCampAdr(i)
End Sub

' Mass upload: sistemul incarca formularul intreg in SAP (niciun pas activ cu {F:...}, de ex. S4, POE).
' Acolo nu conteaza daca template-ul difera putin de cel invatat: nu se citeste nicio celula.
Public Function SistemMassUpload(ByVal profil As String) As Boolean
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long

    On Error GoTo Gata
    If Len(profil) = 0 Then Exit Function
    If Not ProfilExista(profil) Then Exit Function
    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(profil))
    If ws Is Nothing Then Exit Function
    v = EditorPasi.CitestePasi(ws)
    For r = 1 To UBound(v, 1)
        If EditorPasi.EsteActiv(v, r) And InStr(CStr(v(r, EditorPasi.P_VAL)), "{F:") > 0 Then Exit Function
    Next r
    SistemMassUpload = True
Gata:
End Function

' Fisierul seamana cu un template de mass upload (S4, POE): merge pe sistemul lui, fara invatare.
Public Function VariantaMassUpload() As Boolean
    If mStare <> SablonLogica.REC_VARIANTA Then Exit Function
    VariantaMassUpload = SistemMassUpload(mSistem)
End Function

' Un rand pentru Panou (D17). nivel: 0 = fara formular, 1 = recunoscut, 2 = atentie.
Public Function StarePentruPanou(ByVal cale As String, ByRef nivel As Long) As String
    Dim st As String

    nivel = 0
    On Error GoTo Gata
    If Not ExistaSabloane() Then Exit Function
    st = Recunoaste(cale)
    Select Case st
        Case SablonLogica.REC_DA
            nivel = 1
            If Len(mSistem) = 0 Then
                nivel = 2
                StarePentruPanou = "Formular " & mSablon & " recunoscut, dar fara pasi: inregistreaza fluxul (Invata sistem nou)."
            Else
                StarePentruPanou = "Formular " & mSablon & " recunoscut -> sistemul " & mSistem & ". Gata de rulare."
            End If
        Case SablonLogica.REC_VARIANTA
            If VariantaMassUpload() Then
                nivel = 1
                StarePentruPanou = "Template de mass upload ca " & mSablon & " -> sistemul " & mSistem & " (se incarca intreg). Gata de rulare."
            Else
                nivel = 2
                StarePentruPanou = "Seamana cu formularul " & mSablon & ", dar difera. Apasa ""Sablon fisier"" ca sa-l inveti."
            End If
    End Select
Gata:
End Function

' Mesajul pentru un fisier care seamana cu un formular invatat, dar difera.
Public Function MesajVarianta() As String
    MesajVarianta = "Fisierul seamana cu formularul " & mSablon & ", dar are alt format decat cel invatat:" & vbCrLf & _
                    "  " & Replace(mDiferente, "; ", vbCrLf & "  ") & vbCrLf & vbCrLf & _
                    "Nu il rulez, ca sa nu scriu in SAP valori din alte celule." & vbCrLf & _
                    "Invata-l intai: Panou > Fisierul de intrare > ""Sablon fisier""."
End Function

' =====================================================================
'  Rularea (Flux)
' =====================================================================

' La pornirea robotului: recunoaste fisierul si trece pe sistemul formularului.
' Intoarce ce s-a recunoscut (pentru Log) sau "" daca fisierul nu e un formular.
Public Function PregatesteRulare(ByVal cale As String) As String
    Dim st As String

    st = Recunoaste(cale, True)
    If st = SablonLogica.REC_NU And LCase$(Right$(cale, 4)) = ".pdf" Then
        Err.Raise ERR_CONFIG, "Sabloane", MesajFaraFormular()
    End If
    Select Case st
        Case SablonLogica.REC_DA
            If Len(mSistem) = 0 Then
                Err.Raise ERR_CONFIG, "Sabloane", "Fisierul este formularul " & mSablon & ", dar formularul nu are inca pasi (niciun sistem in foaia Sabloane, coloana Sistem)." & vbCrLf & _
                          "Inregistreaza fluxul facut de mana cu ""Invata sistem nou"", cu acest fisier ales, apoi Interpreteaza si Aplica" & _
                          " si leaga-l de sistem in foaia Sabloane (coloana Sistem, randul SABLON " & mSablon & ")."
            End If
            If Not ProfilExista(mSistem) Then
                Err.Raise ERR_CONFIG, "Sabloane", "Formularul " & mSablon & " foloseste pasii sistemului " & mSistem & ", dar sistemul nu exista." & vbCrLf & _
                          "Inregistreaza fluxul cu ""Invata sistem nou"" si aplica-l pe sistemul " & mSistem & ", sau corecteaza coloana Sistem din foaia Sabloane."
            End If
            If StrComp(mSistem, Setari.ProfilActiv(), vbTextCompare) <> 0 Or Setari.ProfilGol() Then
                Setari.CfgSet "SistemActiv", mSistem
                Setari.InvalideazaCache
            End If
            PregatesteRulare = "Formular recunoscut: " & mSablon & " (foaia " & mFoaie & ", " & mNrCamp & " campuri) -> sistemul " & mSistem
        Case SablonLogica.REC_VARIANTA
            If Not VariantaMassUpload() Then Err.Raise ERR_CONFIG, "Sabloane", MesajVarianta()
            ' mass upload: fisierul se incarca intreg, deci diferentele de format nu conteaza
            If StrComp(mSistem, Setari.ProfilActiv(), vbTextCompare) <> 0 Or Setari.ProfilGol() Then
                Setari.CfgSet "SistemActiv", mSistem
                Setari.InvalideazaCache
            End If
            PregatesteRulare = "Template de mass upload ca " & mSablon & " (foaia " & mFoaie & ") -> sistemul " & mSistem
    End Select
End Function

' Pasii scriu valori din formular, dar fisierul ales nu e un formular invatat.
Public Function MesajFaraFormular() As String
    MesajFaraFormular = "Pasii sistemului " & Setari.ProfilActiv() & " scriu valori din formular ({F:...}), " & _
                        "dar fisierul ales nu este un formular invatat" & IIf(Len(mMotiv) > 0, " (" & mMotiv & ")", "") & ":" & vbCrLf & mCale & _
                        IIf(mStare = SablonLogica.REC_VARIANTA, vbCrLf & vbCrLf & MesajVarianta(), vbCrLf & vbCrLf & _
                            "Alege formularul potrivit sau invata-l: Panou > Fisierul de intrare > ""Sablon fisier"".")
End Function

' "" daca valoarea unui pas se poate scrie din formularul recunoscut; altfel de ce nu.
' Cu "A || B": merge daca merge macar una (de ex. {F:AG-Nr}||{F:Auftraggeber (AG)|PARANTEZE}).
Public Function ProblemaValoare(ByVal valoare As String) As String
    Dim alternative() As String
    Dim k As Long
    Dim problema As String, prima As String

    alternative = Split(valoare, "||")
    For k = LBound(alternative) To UBound(alternative)
        problema = ProblemaAlternativa(alternative(k))
        If Len(problema) = 0 Then Exit Function
        If Len(prima) = 0 Then prima = problema
    Next k
    ProblemaValoare = prima
End Function

Private Function ProblemaAlternativa(ByVal s As String) As String
    Dim p As Long, q As Long
    Dim camp As String, forma As String, adr As String, text As String
    Dim val As Variant

    p = InStr(s, "{F:")
    Do While p > 0
        q = InStr(p, s, "}")
        If q = 0 Then
            ProblemaAlternativa = "lipseste } dupa {F:"
            Exit Function
        End If
        DesparteCamp Mid$(s, p + 3, q - p - 3), camp, forma
        If Not ValoareCamp(camp, val, text, adr) Then
            ProblemaAlternativa = "campul '" & camp & "' nu exista in formularul " & mSablon
            Exit Function
        End If
        If StrComp(forma, "RAND_NOU_PO", vbTextCompare) = 0 Or _
           StrComp(forma, "RAND_NOU_PO_PT", vbTextCompare) = 0 Or _
           StrComp(forma, "RAND_NOU_DACA_LIPSESTE", vbTextCompare) = 0 Or _
           StrComp(forma, "RAND_NOU_CENTRU_PT", vbTextCompare) = 0 Then
            ' Referintele adaugate la textul facturii sunt optionale.
        ElseIf StrComp(forma, "PO_VANZARE_PT", vbTextCompare) = 0 And Not EsteVanzarePtCurenta() Then
            ProblemaAlternativa = "'" & camp & "|PO_VANZARE_PT' se foloseste doar la vanzari PT cu ZLA8 / SAN"
            Exit Function
        ElseIf StrComp(forma, "REFERINTA_PT", vbTextCompare) = 0 And Not ReferintaInLocDePoPtCurenta() Then
            ProblemaAlternativa = "'" & camp & "|REFERINTA_PT' se foloseste doar la PT cu ZLA7 / SWP"
            Exit Function
        ElseIf StrComp(forma, "PO_OPTIONAL_PT", vbTextCompare) = 0 Then
            ' v3.95: si dupa avertismentul pentru formularul fara PO (Flux.AvertizarePoLipsaPt)
            If Not SablonLogica.EsteVanzarePt(val, text) And Not mPoLipsaPtAcceptat Then
                ProblemaAlternativa = "Purch. Order No. poate ramane gol doar pentru vanzari PT cu ZLA8 / SAN."
                Exit Function
            End If
        ElseIf EsteGoala(val, text) Then
            ProblemaAlternativa = "'" & camp & "' (celula " & adr & ") e gol in fisier"
            Exit Function
        ElseIf Len(SablonLogica.FormateazaCamp(val, text, forma)) = 0 Then
            ProblemaAlternativa = "'" & camp & "|" & forma & "' da un text gol (celula " & adr & " = '" & _
                                  ScurtTxt(SablonLogica.TextAfisat(val, text)) & "')"
            Exit Function
        End If
        p = InStr(q, s, "{F:")
    Loop
End Function

' Randuri de tabel completate in fisier pe care pasii nu le scriu (de ex. a doua pozitie).
Public Function AvertizareRanduri(ByVal textPasi As String) As String
    Dim lista As String, baza As String, nume2 As String, avertizare As String
    Dim nume() As String
    Dim i As Long, k As Long, j As Long, idx As Long

    lista = SablonLogica.CampuriDinText(textPasi)
    If Len(lista) = 0 Then Exit Function
    nume = Split(lista, vbLf)
    For k = LBound(nume) To UBound(nume)
        idx = SablonLogica.IndexTabel(nume(k), baza)
        If idx > 0 And Not EsteCampAntetPt(baza) Then
            For j = 1 To 20
                If j <> idx Then
                    nume2 = baza & " [" & j & "]"
                    i = IndexCamp(nume2)
                    If i > 0 Then
                        If Not ValoareGoala(i) And InStr(1, vbLf & lista & vbLf, vbLf & nume2 & vbLf, vbTextCompare) = 0 Then
                            If InStr(1, avertizare, "'" & nume2 & "'", vbTextCompare) = 0 Then
                                avertizare = avertizare & vbCrLf & "  - '" & nume2 & "' = " & ScurtTxt(SablonLogica.TextAfisat(mCampVal(i), mCampText(i)))
                            End If
                        End If
                    End If
                End If
            Next j
        End If
    Next k
    If mPozitieCentruPtDiferit > 0 And InStr(1, lista, "Sender-CO-Objekt in der GmbH (3)", vbTextCompare) > 0 Then
        avertizare = avertizare & vbCrLf & "  - centrul de cost de la pozitia " & mPozitieCentruPtDiferit & _
                    " difera de cel din prima pozitie."
    End If
    AvertizareRanduri = avertizare
End Function

Private Function EsteCampAntetPt(ByVal baza As String) As Boolean
    If mNrPozitiiPt = 0 Then Exit Function
    Select Case baza
        Case "Empfänger CO-Objekt (beim Kunden)", "Sender-CO-Objekt in der GmbH (3)"
            EsteCampAntetPt = True
    End Select
End Function

' Inlocuieste {F:camp} si {F:camp|forma} cu valorile din formular.
' "A || B": prima alternativa care se poate scrie toata.
Public Function InlocuiesteCampuri(ByVal s As String) As String
    Dim alternative() As String
    Dim k As Long

    If InStr(s, "||") > 0 Then
        alternative = Split(s, "||")
        For k = LBound(alternative) To UBound(alternative)
            If Len(ProblemaAlternativa(alternative(k))) = 0 Then
                InlocuiesteCampuri = Trim$(InlocuiesteUna(alternative(k)))
                Exit Function
            End If
        Next k
        Err.Raise ERR_CONFIG, "Sabloane", "Nicio varianta din '" & s & "' nu se poate scrie: " & ProblemaValoare(s)
    End If
    InlocuiesteCampuri = InlocuiesteUna(s)
End Function

Private Function InlocuiesteUna(ByVal s As String) As String
    Dim p As Long, q As Long
    Dim camp As String, forma As String, valoare As String, adr As String, text As String
    Dim val As Variant

    p = InStr(s, "{F:")
    Do While p > 0
        q = InStr(p, s, "}")
        If q = 0 Then Exit Do
        DesparteCamp Mid$(s, p + 3, q - p - 3), camp, forma
        If Not ValoareCamp(camp, val, text, adr) Then
            Err.Raise ERR_CONFIG, "Sabloane", "Campul '" & camp & "' nu exista in formularul " & IIf(Len(mSablon) > 0, mSablon, "(niciunul recunoscut)") & "."
        End If
        If StrComp(forma, "RAND_NOU_DACA_LIPSESTE", vbTextCompare) = 0 Then
            ' pe rand nou, doar daca nu e deja in textul scris inainte de el in acest pas
            valoare = SablonLogica.RandNouDacaLipseste(Left$(s, p - 1), val, text)
        ElseIf StrComp(forma, "RAND_NOU_PO", vbTextCompare) = 0 Then
            ' "PO <numar>" pe rand nou, doar daca e un PO si numarul nu e deja in text
            valoare = SablonLogica.RandNouPO(Left$(s, p - 1), val, text)
        ElseIf StrComp(forma, "RAND_NOU_PO_PT", vbTextCompare) = 0 Then
            ' PT (v3.74): la ZLA8 / SAN tot textul din Vertragsnummer pe rand nou (PO-ul si tichetul CS
            ' trebuie sa fie pe document); la celelalte combinatii ca RAND_NOU_PO
            If IsError(val) Then
                val = Empty
                text = ""
            End If
            If EsteVanzarePtCurenta() Then
                valoare = SablonLogica.TextVanzarePt(Left$(s, p - 1), val, text)
            Else
                valoare = SablonLogica.RandNouPO(Left$(s, p - 1), val, text)
            End If
        ElseIf StrComp(forma, "PO_VANZARE_PT", vbTextCompare) = 0 Then
            ' PT (v3.74): Purch. Order No. la ZLA8 / SAN si din "PurchaseOrderNr.'..." (H75); altfel nimic
            If EsteVanzarePtCurenta() Then valoare = SablonLogica.FormateazaCamp(val, text, forma) Else valoare = ""
        ElseIf StrComp(forma, "REFERINTA_PT", vbTextCompare) = 0 Then
            ' PT (v4.11): la ZLA7 / SWP, in locul PO-ului, referinta din Vertragsnummer (H75)
            If ReferintaInLocDePoPtCurenta() Then valoare = SablonLogica.FormateazaCamp(val, text, forma) Else valoare = ""
        ElseIf StrComp(forma, "TEXT_PO_EP1", vbTextCompare) = 0 Then
            ' EP1 (v3.73): caseta Text din F-22, "Purchase Order: <nr>" la JackR_EP1, "PO: <nr>" la Spares / Chargeable
            valoare = Ep1Logica.TextPoF22(EsteJackR(), SablonLogica.TextAfisat(val, text))
        ElseIf StrComp(forma, "CENTRU_ANTET_PT", vbTextCompare) = 0 Then
            ' v3.95: la ZLA3 / SRD si ZLA7 / SSU (v4.11: si ZLA7 / SWP) SAP nu cere centru de cost: blocul Centru cost se sare
            If FaraCentruPtCurenta() Then
                valoare = ""
            Else
                valoare = SablonLogica.CentruCostPt(EsteVanzarePtCurenta(), val, text)
            End If
        ElseIf StrComp(forma, "RAND_NOU_CENTRU_PT", vbTextCompare) = 0 Then
            valoare = SablonLogica.CentruCostPt(EsteVanzarePtCurenta(), val, text, True, Left$(s, p - 1))
        ElseIf StrComp(forma, "SCB_PT", vbTextCompare) = 0 Or StrComp(forma, "FARA_SCB_PT", vbTextCompare) = 0 Then
            ' v4.06: la ZLA3 / SRD SAP pune singur SCB Ind.; v4.07: clientul 763144 cu ZLA3 / SGK nu are SCB Ind.
            ' Atunci blocul SCB se sare si Conditions il deschide blocul Fara SCB.
            valoare = SablonLogica.ScbPt(FaraScbPt(), val, text, (StrComp(forma, "FARA_SCB_PT", vbTextCompare) = 0))
        Else
            valoare = SablonLogica.FormateazaCamp(val, text, forma)
        End If
        s = Left$(s, p - 1) & valoare & Mid$(s, q + 1)
        p = InStr(p + Len(valoare), s, "{F:")
    Loop
    InlocuiesteUna = s
End Function

' v3.99: caseta Text din F-22 are 50 de caractere; un text de 50 o umple si SAP sare singur in PstKy, iar
' TAB*2 de dupa (butonul Long Texts, PstKy) ajunge in SGL Ind. Cu cel mult 49 cursorul ramane in Text.
Private Sub DesparteCamp(ByVal token As String, ByRef camp As String, ByRef forma As String)
    SablonLogica.DesparteSubstituent token, camp, forma
    If EsteCererePdf() And StrComp(forma, "TEXT_PO_EP1", vbTextCompare) = 0 Then
        camp = "Text Description"
        forma = "STANGA:49"
    ElseIf EsteContractsTeam() And StrComp(forma, "TEXT_PO_EP1", vbTextCompare) = 0 Then
        ' v3.96: fara PO; caseta Text din F-22 primeste Any other details (C41)
        camp = "Any Other Details"
        forma = "STANGA:49"
    End If
End Sub

Private Function EsteVanzarePtCurenta() As Boolean
    Dim val As Variant
    Dim text As String, adr As String

    If ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then
        EsteVanzarePtCurenta = SablonLogica.EsteVanzarePt(val, text)
    End If
End Function

' PT (v3.95): ZLA3 / SRD sau ZLA7 / SSU (v4.11: si ZLA7 / SWP), combinatiile la care SAP nu cere centru de cost.
Private Function FaraCentruPtCurenta() As Boolean
    Dim val As Variant
    Dim text As String, adr As String

    If ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then
        FaraCentruPtCurenta = SablonLogica.FaraCentruCombinatiePt(val, text)
    End If
End Function

' PT (v4.11): ZLA7 / SWP, Purch. Order No. primeste referinta din Vertragsnummer (H75) in locul PO-ului.
Private Function ReferintaInLocDePoPtCurenta() As Boolean
    Dim val As Variant
    Dim text As String, adr As String

    If ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then
        ReferintaInLocDePoPtCurenta = SablonLogica.ReferintaInLocDePoPt(val, text)
    End If
End Function

' PT: robotul nu scrie SCB Ind. (v4.06: ZLA3 / SRD, SAP il pune singur; v4.07: clientul 763144 cu ZLA3 / SGK;
' v4.08: Kundesitz Inland, SCB Ind. e gri in SAP la clientii din Germania).
Public Function FaraScbPt() As Boolean
    FaraScbPt = (Len(MotivFaraScbPtCurent()) > 0)
End Function

' De ce robotul nu scrie SCB Ind. (pentru Log); "" = il scrie, daca formularul are cod.
Public Function MotivFaraScbPtCurent() As String
    Dim val As Variant
    Dim text As String, adr As String

    If mScbGriPt Then
        MotivFaraScbPtCurent = "SCB Ind. e gri in SAP la aceasta comanda (vazut la rulare: dupa SCB nu s-a deschis Conditions)"
        Exit Function
    End If
    If ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then
        MotivFaraScbPtCurent = SablonLogica.MotivFaraScbPt(val, text, ClientPt(), KundesitzPt())
    End If
End Function

' PT (v4.12): Flux a vazut ca, dupa blocul SCB, tabul Conditions nu s-a deschis (SCB Ind. gri in SAP): comanda se
' reia fara SCB. Tine pana la urmatoarea recunoastere a formularului (tichetul urmator).
Public Sub MarcheazaScbGriPt()
    mScbGriPt = True
End Sub

Public Function ScbGriPt() As Boolean
    ScbGriPt = mScbGriPt
End Function

' PT (v4.08): Kundesitz (Inland/Ausland) din formular (G12); "" daca formularul nu-l are.
Private Function KundesitzPt() As String
    Dim val As Variant
    Dim text As String, adr As String

    If ValoareCamp(CAMP_KUNDESITZ, val, text, adr) Then
        If Not IsError(val) Then KundesitzPt = SablonLogica.TextAfisat(val, text)
    End If
End Function

' PT (v4.07): clientul din formular, ca la Sold-To (pasul 14 din Pasi_PT); "" daca nu se poate afla.
Private Function ClientPt() As String
    On Error Resume Next
    ClientPt = InlocuiesteCampuri(CLIENT_PT)
    If Err.Number <> 0 Then ClientPt = ""
    Err.Clear
End Function

' PT (v3.95): combinatia Auftragsart+Auftragsgrund a formularului (de ex. "ZLA3 SGK"), pentru mesaje.
Public Function CombinatiePt() As String
    Dim val As Variant
    Dim text As String, adr As String

    If ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then CombinatiePt = SablonLogica.TextAfisat(val, text)
End Function

' PT (v3.95): pasul Purch. Order No. (cu |PO_OPTIONAL_PT}) nu are niciun PO in formular, iar comanda nu e ZLA8 / SAN:
' valoarea nu se poate scrie acum, dar s-ar putea dupa AcceptaPoLipsaPt (campul ramane gol).
Public Function PoLipsaPt(ByVal valoare As String) As Boolean
    Dim vechi As Boolean

    If InStr(1, valoare, "|PO_OPTIONAL_PT}", vbTextCompare) = 0 Then Exit Function
    If Len(ProblemaValoare(valoare)) = 0 Then Exit Function
    vechi = mPoLipsaPtAcceptat
    mPoLipsaPtAcceptat = True
    PoLipsaPt = (Len(ProblemaValoare(valoare)) = 0)
    mPoLipsaPtAcceptat = vechi
End Function

' PT (v3.95): utilizatorul a ales Da la avertismentul fara PO (sau nu a apasat nimic): Purch. Order No. ramane gol.
' Tine pana la urmatoarea recunoastere a formularului.
Public Sub AcceptaPoLipsaPt()
    mPoLipsaPtAcceptat = True
End Sub

' PT (v3.74): la ZLA8 / SAN, Vertragsnummer (H75) intra in textul facturii si trebuie sa aiba PO-ul si tichetul
' CS. Intoarce ce lipseste ("" = are ambele, sau nu e ZLA8 / SAN); vertrag = textul din H75, pentru mesaj.
Public Function LipsaReferinteVanzarePt(ByRef vertrag As String) As String
    Dim val As Variant
    Dim text As String, adr As String

    vertrag = ""
    If Not EsteVanzarePtCurenta() Then Exit Function
    If ValoareCamp("Vertragsnummer", val, text, adr) Then
        If IsError(val) Then
            val = Empty
            text = ""
        End If
        vertrag = SablonLogica.TextSimplu(val, text)
    End If
    LipsaReferinteVanzarePt = SablonLogica.LipsaReferinteVanzarePt(vertrag)
End Function

' PT (v3.73): combinatia Auftragsart+Auftragsgrund cere centru de cost (nu e ZLA8 / SAN; din v3.95 nici ZLA3 / SRD,
' ZLA7 / SSU; din v4.11 nici ZLA7 / SWP), dar J35 nu are unul
' (gol sau Profit Center). combinatie si centru sunt pentru mesaj.
Public Function LipsaCentruCostPt(ByRef combinatie As String, ByRef centru As String) As Boolean
    Dim val As Variant
    Dim text As String, adr As String

    combinatie = ""
    centru = ""
    If Not ValoareCamp("Auftragsart+Auftragsgrund", val, text, adr) Then Exit Function
    combinatie = SablonLogica.TextAfisat(val, text)
    If SablonLogica.EsteVanzarePt(val, text) Then Exit Function
    If SablonLogica.FaraCentruCombinatiePt(val, text) Then Exit Function    ' v3.95: ZLA3 / SRD, ZLA7 / SSU; v4.11: ZLA7 / SWP
    If Not ValoareCamp("Sender-CO-Objekt in der GmbH (3) [1] J35", val, text, adr) Then Exit Function
    If IsError(val) Then
        val = Empty
        text = ""
    End If
    centru = SablonLogica.TextAfisat(val, text)
    LipsaCentruCostPt = SablonLogica.FaraCentruCostPt(val, text, TextCamp("Sender-CO-Objekt in der GmbH (3) [1]"))
End Function

' Valoarea unui camp din formularul recunoscut; Empty daca lipseste sau e o eroare (#N/A).
Public Function ValoareFormular(ByVal camp As String) As Variant
    Dim val As Variant
    Dim text As String, adr As String

    ValoareFormular = Empty
    If Not ValoareCamp(camp, val, text, adr) Then Exit Function
    If IsError(val) Then Exit Function
    ValoareFormular = val
End Function

' EP1 Spares (v3.48): cate produse are formularul (pozitiile [1]-[10] cu Description).
Public Function NrProduseSpares() As Long
    Dim j As Long

    For j = 1 To 10
        If Len(Trim$(TextCamp("Description [" & j & "]"))) > 0 Then NrProduseSpares = NrProduseSpares + 1
    Next j
End Function

' EP1 (v3.48 Spares, v3.57 Chargeable): textul de corespondenta din formular, randuri cu vbCr.
Public Function TextSparesFormular() As String
    Dim d() As Variant, pn() As Variant, q() As Variant, t() As Variant
    Dim j As Long, n As Long

    If EsteCererePdf() Then
        ReDim d(1 To 1)
        d(1) = TextCamp("Text Description")
        TextSparesFormular = Ep1Logica.TextJackR(TextCamp("Contact Name at Company"), d, 1)
        Exit Function
    End If
    If EsteJackR() Or EsteIntercompany() Or EsteContractsTeam() Then
        ReDim d(1 To 7)
        For j = 1 To 6
            d(j) = TextCamp("Text Description [" & j & "]")
        Next j
        n = 6
        If EsteContractsTeam() Then
            ' v3.96: Any other details (C41) la sfarsitul textului de corespondenta, pe randul lui
            n = 7
            d(7) = TextCamp("Any Other Details")
        End If
        If EsteIntercompany() Then
            ' v3.85: in locul lui C30 (alt PO) randul formularului din Description, de ex. "PO8700000154 SLA HCGB ..."
            If Len(mRandDescriereIc) > 0 Then
                d(1) = mRandDescriereIc
            ElseIf Len(TextCamp("Purchase Order Number")) > 0 Then
                d(1) = "PO" & TextCamp("Purchase Order Number")
            End If
        End If
        TextSparesFormular = Ep1Logica.TextJackR(TextCamp("Contact Name at Company"), d, n)
        Exit Function
    End If
    If EsteChargeable() Then
        TextSparesFormular = Ep1Logica.TextChargeable(TextCamp("Contact Name at Company"), TextCamp("Text Description"), _
                                                      TextCamp("SAP Text"), TextCamp("SAP Code"))
        Exit Function
    End If
    ReDim d(1 To 10): ReDim pn(1 To 10): ReDim q(1 To 10): ReDim t(1 To 10)
    For j = 1 To 10
        If Len(Trim$(TextCamp("Description [" & j & "]"))) > 0 Then
            n = n + 1
            d(n) = TextCamp("Description [" & j & "]")
            pn(n) = TextCamp("Part No. [" & j & "]")
            q(n) = TextCamp("Quantity [" & j & "]")
            t(n) = ValoareFormular("Totals [" & j & "]")
        End If
    Next j
    TextSparesFormular = Ep1Logica.TextSpares(TextCamp("Contact Name at Company"), TextCamp("Purchase Order Number"), _
                                              TextCamp("General Text"), d, pn, q, t, n, ValoareFormular("Freight"), _
                                              ValoareFormular("Packing"), TextCamp("Currency"))
End Function

' EP1 Spares (v3.48): codul de TVA dupa VAT / Net din formular: O3, S1, "0" (A4/A0 de ales) sau "" (necunoscut).
Public Function CodTvaFormular() As String
    Dim vat As Variant, net As Variant
    Dim cod As String

    If EsteIntercompany() Then
        ' v3.85: intercompany fara TVA: codul fix din Config (coloana EP1), implicit A4 (ca in inregistrare)
        cod = UCase$(Trim$(Setari.CfgPentruProfil("CodTvaIntercompany", Binder.SISTEM_SPARES, "A4")))
        If Len(cod) = 0 Then cod = "A4"
        If cod Like "[A-Z0-9][A-Z0-9]" Then CodTvaFormular = cod
        Exit Function
    End If

    vat = ValoareFormular("VAT")
    net = ValoareFormular("Net")
    If IsEmpty(vat) Or IsEmpty(net) Then Exit Function
    If Not IsNumeric(vat) Or Not IsNumeric(net) Then Exit Function
    CodTvaFormular = Ep1Logica.CodTva(CDbl(vat), CDbl(net))
End Function

' Textul afisat al unui camp ("" daca lipseste sau e eroare).
Private Function TextCamp(ByVal camp As String) As String
    Dim val As Variant
    Dim text As String, adr As String

    If Not ValoareCamp(camp, val, text, adr) Then Exit Function
    If IsError(val) Then Exit Function
    TextCamp = SablonLogica.TextAfisat(val, text)
End Function

' Valorile formularului pentru "Invata sistem nou": C(i, 1..4) = nume, valoare,
' text afisat, descriere. Doar campurile completate.
Public Function CampuriPentruInterpretare(ByVal cale As String, ByRef C As Variant, ByRef nC As Long, _
                                          ByRef sablon As String, ByRef sistem As String) As Boolean
    Dim i As Long, k As Long
    Dim rez() As Variant

    nC = 0
    sablon = ""
    sistem = ""
    If Len(cale) = 0 Then Exit Function
    If Recunoaste(cale, True) <> SablonLogica.REC_DA Then Exit Function
    ReDim rez(1 To IIf(mNrCamp > 0, mNrCamp, 1), 1 To 4)
    For i = 1 To mNrCamp
        If Not ValoareGoala(i) Then
            k = k + 1
            rez(k, 1) = mCampNume(i)
            rez(k, 2) = mCampVal(i)
            rez(k, 3) = mCampText(i)
            rez(k, 4) = mCampNume(i) & " (" & mCampAdr(i) & ")"
        End If
    Next i
    nC = k
    C = rez
    sablon = mSablon
    sistem = mSistem
    CampuriPentruInterpretare = True
End Function

' Dupa "Aplica" din Propunere: formularul ruleaza cu pasii acestui sistem.
Public Sub LeagaSistem(ByVal sablon As String, ByVal sistem As String)
    Dim ws As Worksheet
    Dim r As Long, ultim As Long

    Set ws = Foi.FoaieDupaNume(FOAIE_SABLOANE)
    If ws Is Nothing Then Exit Sub
    ultim = ws.Cells(ws.Rows.Count, SB_SABLON).End(xlUp).Row
    For r = RAND_CAP_SAB + 1 To ultim
        If StrComp(Trim$(CStr(ws.Cells(r, SB_SABLON).Value)), sablon, vbTextCompare) = 0 And _
           UCase$(Trim$(CStr(ws.Cells(r, SB_TIP).Value))) = TIP_SABLON Then
            ws.Cells(r, SB_SISTEM).Value = sistem
        End If
    Next r
    mCheie = ""
End Sub

Public Function ExistaSabloane() As Boolean
    Dim D As Variant, n As Long

    If CitesteDefinitii(D, n) Then ExistaSabloane = (NumarSabloane(D, n) > 0)
End Function

' Sistemele care ruleaza doar formulare (au un sablon legat de ele).
Public Function EsteSistemDeFormular(ByVal sistem As String) As Boolean
    Dim D As Variant, n As Long, r As Long

    If Not CitesteDefinitii(D, n) Then Exit Function
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_SABLON Then
            If StrComp(Trim$(CStr(D(r, SB_SISTEM))), sistem, vbTextCompare) = 0 Then
                EsteSistemDeFormular = True
                Exit Function
            End If
        End If
    Next r
End Function

' =====================================================================
'  Butoanele
' =====================================================================

' Panou > "Sablon fisier": ce e fisierul ales si, la nevoie, invatarea.
Public Sub ButonSablon()
    Dim cale As String, motiv As String, nume As String, st As String
    Dim r As Long

    If Flux.InRulare Or Inregistrare.InRulare Then
        MsgBox "Opreste intai robotul sau inregistrarea.", vbExclamation, "Robot SAP"
        Exit Sub
    End If
    cale = CaleCurenta(motiv)
    If Len(cale) = 0 Then
        MsgBox motiv, vbExclamation, "Robot SAP"
        Exit Sub
    End If
    nume = Mid$(cale, InStrRev(cale, "\") + 1)
    Application.StatusBar = "Robot SAP: verific formularul..."
    st = Recunoaste(cale, True)
    Application.StatusBar = False

    Select Case st
        Case SablonLogica.REC_DA
            r = MsgBox("Fisierul " & nume & " este formularul " & mSablon & " (foaia " & mFoaie & ")." & vbCrLf & _
                       "Pasii: sistemul " & IIf(Len(mSistem) > 0, mSistem, "(niciunul inca - inregistreaza fluxul cu Invata sistem nou)") & "." & vbCrLf & vbCrLf & _
                       RezumatValori(10) & vbCrLf & _
                       "Da = il invat din nou (inlocuiesc definitia)" & vbCrLf & _
                       "Nu = arata foaia Sabloane", vbYesNoCancel + vbInformation + vbDefaultButton2, "Robot SAP - formular")
            If r = vbYes Then InvataSablonul cale
            If r = vbNo Then ArataFoaia
        Case SablonLogica.REC_VARIANTA
            r = MsgBox("ATENTIE: " & MesajVarianta() & vbCrLf & vbCrLf & _
                       "Il invat acum ca varianta noua a formularului " & mSablon & "?", vbYesNo + vbExclamation, "Robot SAP - formular")
            If r = vbYes Then InvataSablonul cale
        Case Else
            r = MsgBox("Fisierul " & nume & " nu este un formular invatat" & IIf(Len(mMotiv) > 0, " (" & mMotiv & ")", "") & "." & vbCrLf & vbCrLf & _
                       "Il invat acum ca formular (sablon)? Robotul gaseste singur etichetele si campurile, " & _
                       "iar apoi recunoaste orice fisier cu acelasi format.", vbYesNo + vbQuestion, "Robot SAP - formular")
            If r = vbYes Then InvataSablonul cale
    End Select
    Interfata.ActualizeazaSigur
End Sub

Public Sub ArataFoaia()
    Dim ws As Worksheet

    Set ws = AsiguraFoaie()
    ws.Activate
    ws.Range("A" & (RAND_CAP_SAB + 1)).Select
End Sub

Public Sub VerificaFisierul()
    ButonSablon
End Sub

' Invata formularul: etichetele si campurile, in foaia Sabloane.
Public Sub InvataSablonul(Optional ByVal cale As String = "")
    Dim wb As Workbook, ws As Worksheet
    Dim alMeu As Boolean
    Dim motiv As String, foaie As String, nume As String, sistem As String, implicit As String
    Dim variantaDe As String, sistemVariantei As String
    Dim V As Variant, F As Variant, B As Variant, DV As Variant, G As Variant, AR As Variant, AC As Variant
    Dim nR As Long, nC As Long
    Dim campuri As Variant, etichete As Variant, nCampuri As Long, nEtichete As Long
    Dim exemple() As String
    Dim i As Long, nPasi As Long
    Dim lipsa As String, folosite As String
    Dim nrErr As Long, descr As String

    If Len(cale) = 0 Then cale = CaleCurenta(motiv)
    If Len(cale) = 0 Then
        MsgBox motiv, vbExclamation, "Robot SAP"
        Exit Sub
    End If
    ' varianta a unui formular cunoscut? (pastrez numele si sistemul lui)
    If Recunoaste(cale, True) = SablonLogica.REC_VARIANTA Or mStare = SablonLogica.REC_DA Then
        variantaDe = mSablon
        sistemVariantei = mSistem
    End If

    On Error GoTo Eroare
    Application.StatusBar = "Robot SAP: citesc formularul..."
    Set wb = DeschideRegistru(cale, alMeu)
    foaie = AlegeFoaia(wb)
    If Len(foaie) = 0 Then GoTo Renunta
    Set ws = wb.Worksheets(foaie)

    Application.StatusBar = "Robot SAP: invat formularul (etichete, campuri)..."
    CitesteFoaiaComplet ws, V, F, B, DV, G, AR, AC, nR, nC
    SablonLogica.AnalizeazaFoaie V, F, B, DV, G, AR, AC, nR, nC, campuri, nCampuri, etichete, nEtichete
    If nCampuri = 0 Or nEtichete < 3 Then
        Application.StatusBar = False
        MsgBox "Foaia " & foaie & " nu pare un formular (am gasit " & nEtichete & " etichete si " & nCampuri & " campuri).", vbExclamation, "Robot SAP"
        GoTo Renunta
    End If
    ReDim exemple(1 To nCampuri)
    For i = 1 To nCampuri
        exemple(i) = SablonLogica.TextAfisat(ws.Cells(CLng(campuri(i, SablonLogica.CA_RAND)), CLng(campuri(i, SablonLogica.CA_COL))).Value, _
                                             CStr(ws.Cells(CLng(campuri(i, SablonLogica.CA_RAND)), CLng(campuri(i, SablonLogica.CA_COL))).Text))
    Next i
    Application.StatusBar = False

    ' numele formularului si sistemul cu pasii lui
    implicit = NumeImplicit(variantaDe, foaie)
    nume = Trim$(InputBox("Am gasit " & nCampuri & " campuri si " & nEtichete & " etichete in foaia " & foaie & "." & vbCrLf & vbCrLf & _
                          "Cum se numeste formularul? (litere, cifre, _ )" & _
                          IIf(Len(variantaDe) > 0, vbCrLf & "Acelasi nume (" & variantaDe & ") = inlocuiesc definitia veche.", ""), _
                          "Robot SAP - invata formularul", implicit))
    If Len(nume) = 0 Then GoTo Renunta
    motiv = NumeInvalid(nume)
    If Len(motiv) > 0 Then
        MsgBox motiv, vbExclamation, "Robot SAP"
        GoTo Renunta
    End If
    implicit = SistemImplicit(nume, sistemVariantei)
    sistem = Trim$(InputBox("Cu pasii carui sistem ruleaza formularul " & nume & "?" & vbCrLf & vbCrLf & _
                            "Sisteme: " & ListaProfile() & vbCrLf & _
                            "Poti scrie si un nume nou: sistemul se creeaza cand aplici inregistrarea (Invata sistem nou).", _
                            "Robot SAP - invata formularul", implicit))
    If Len(sistem) = 0 Then GoTo Renunta

    ScrieSablon nume, foaie, sistem, Mid$(cale, InStrRev(cale, "\") + 1), campuri, nCampuri, etichete, nEtichete, exemple
    If alMeu Then InchideRegistru wb
    alMeu = False
    mCheie = ""
    Recunoaste cale, True

    ' pasii existenti ai sistemului: ce campuri folosesc si daca le are formularul nou
    If ProfilExista(sistem) Then
        folosite = CampuriFolositeDeSistem(sistem, nPasi)
        If Len(folosite) > 0 Then lipsa = CampuriLipsa(folosite, campuri, nCampuri)
    End If

    ArataFoaia
    Interfata.ActualizeazaSigur
    MsgBox "Am invatat formularul " & nume & " (foaia " & foaie & "):" & vbCrLf & _
           "  - " & nCampuri & " campuri (valorile pe care le pot scrie in SAP)," & vbCrLf & _
           "  - " & nEtichete & " etichete, dupa care il recunosc." & vbCrLf & vbCrLf & _
           IIf(Len(folosite) = 0, _
               "Urmatorul pas: cu acest fisier ales, apasa ""Invata sistem nou"" si fa de mana fluxul in SAP " & _
               "(de ex. VA01, apoi VF01). La interpretare leg singur valorile tastate de campurile formularului.", _
               IIf(Len(lipsa) = 0, "Pasii sistemului " & sistem & " folosesc " & CampuriNumar(folosite) & " campuri: toate exista si in acest formular. Poti rula.", _
                   "ATENTIE: pasii sistemului " & sistem & " folosesc campuri care nu exista in acest formular:" & vbCrLf & lipsa & vbCrLf & _
                   "Inregistreaza din nou fluxul (Invata sistem nou) cu acest fisier, sau corecteaza numele in foaia Sabloane.")) & vbCrLf & vbCrLf & _
           "Numele campurilor le poti corecta in foaia Sabloane (coloana Nume), inainte de inregistrare.", _
           IIf(Len(lipsa) = 0, vbInformation, vbExclamation), "Robot SAP - formular invatat"
    Exit Sub

Renunta:
    Application.StatusBar = False
    If alMeu Then InchideRegistru wb
    Exit Sub

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.StatusBar = False
    If alMeu Then InchideRegistru wb
    MsgBox "Nu am putut invata formularul:" & vbCrLf & descr, vbExclamation, "Robot SAP"
End Sub

' =====================================================================
'  Foaia Sabloane
' =====================================================================
Public Function AsiguraFoaie() As Worksheet
    Dim ws As Worksheet

    Set ws = Foi.FoaieSauNoua(FOAIE_SABLOANE)
    If CStr(ws.Cells(RAND_CAP_SAB, SB_OBS).Value) <> "Observatii" Then FormateazaFoaie ws
    Set AsiguraFoaie = ws
End Function

Private Sub FormateazaFoaie(ByVal ws As Worksheet)
    Dim zona As Range
    Dim latimi As Variant
    Dim c As Long
    Dim ecran As Boolean

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    With ws.Cells
        .Font.Name = FONT_UI
        .Font.Size = 9
        .Font.Color = CUL_TEXT
        .VerticalAlignment = xlTop
    End With
    Tema.Banner ws, SB_NR_COL, "SABLOANE  -  formularele de intrare invatate", _
        "Robotul recunoaste un formular dupa ETICHETE si citeste CAMPURILE lui. In pasi: {F:Nume} sau {F:Nume|forma}. " & _
        "SABLON = formularul si sistemul cu pasii lui. Numele campurilor se pot corecta (inainte de inregistrare)."
    latimi = Array(16, 10, 18, 8, 42, 34, 14, 60)
    For c = 1 To SB_NR_COL
        ws.Columns(c).ColumnWidth = latimi(c - 1)
    Next c
    ws.Range(ws.Cells(RAND_CAP_SAB + 1, 1), ws.Cells(ws.Rows.Count, SB_NR_COL)).NumberFormat = "@"
    ws.Cells(RAND_CAP_SAB, 1).Resize(1, SB_NR_COL).Value = _
        Array("Sablon", "Tip", "Foaie", "Celula", "Nume", "Valoare exemplu", "Sistem", "Observatii")
    Tema.CapTabel ws.Range(ws.Cells(RAND_CAP_SAB, 1), ws.Cells(RAND_CAP_SAB, SB_NR_COL))

    Set zona = ws.Range(ws.Cells(RAND_CAP_SAB + 1, 1), ws.Cells(ws.Rows.Count, SB_NR_COL))
    zona.FormatConditions.Delete
    Tema.RegulaCF zona, "=$B7=""SABLON""", CUL_FUNDAL_ALBASTRU, CUL_NAVY, True, False, True
    Tema.RegulaCF zona, "=$B7=""ETICHETA""", -1, CUL_SLATE, False, False, True

    Tema.ButonBara ws, "btnSabVerifica", Sym(9673) & "Fisierul ales", "Sabloane.ButonSablon", 0, 132, CUL_ACCENT, CUL_ALB
    Tema.ButonBara ws, "btnSabPanou", Sym(8962) & "Panou", "Interfata.ArataPanou", 1, 132, CUL_NAVY, CUL_ALB
    ws.Tab.Color = CUL_ACCENT
    Tema.AspectFereastra ws, RAND_CAP_SAB, 0
    Application.ScreenUpdating = ecran
End Sub

' Inlocuieste randurile formularului "nume" cu cele noi (SABLON, CAMP-uri, ETICHETE).
Private Sub ScrieSablon(ByVal nume As String, ByVal foaie As String, ByVal sistem As String, ByVal fisier As String, _
                        ByRef campuri As Variant, ByVal nCampuri As Long, ByRef etichete As Variant, ByVal nEtichete As Long, _
                        ByRef exemple() As String)
    Dim ws As Worksheet
    Dim D As Variant, n As Long
    Dim rez() As Variant
    Dim r As Long, k As Long, i As Long, c As Long, total As Long
    Dim obs As String
    Dim ecran As Boolean

    Set ws = AsiguraFoaie()
    CitesteDefinitii D, n

    ' randurile celorlalte formulare raman; ale acestuia se refac
    For r = 1 To n
        If StrComp(Trim$(CStr(D(r, SB_SABLON))), nume, vbTextCompare) <> 0 Then total = total + 1
    Next r
    total = total + 1 + nCampuri + nEtichete
    ReDim rez(1 To total, 1 To SB_NR_COL)
    k = 0
    For r = 1 To n
        If StrComp(Trim$(CStr(D(r, SB_SABLON))), nume, vbTextCompare) <> 0 Then
            k = k + 1
            For c = 1 To SB_NR_COL
                rez(k, c) = CStr(D(r, c))
            Next c
        End If
    Next r

    k = k + 1
    rez(k, SB_SABLON) = nume
    rez(k, SB_TIP) = TIP_SABLON
    rez(k, SB_FOAIE) = foaie
    rez(k, SB_CELULA) = ""
    rez(k, SB_NUME) = nume
    rez(k, SB_EXEMPLU) = fisier
    rez(k, SB_SISTEM) = sistem
    rez(k, SB_OBS) = "invatat " & Format$(Now, "dd.mm.yyyy hh:nn") & ": " & nCampuri & " campuri, " & nEtichete & " etichete"
    For i = 1 To nCampuri
        k = k + 1
        rez(k, SB_SABLON) = nume
        rez(k, SB_TIP) = TIP_CAMP
        rez(k, SB_FOAIE) = foaie
        rez(k, SB_CELULA) = SablonLogica.Adresa(CLng(campuri(i, SablonLogica.CA_RAND)), CLng(campuri(i, SablonLogica.CA_COL)))
        rez(k, SB_NUME) = CStr(campuri(i, SablonLogica.CA_NUME))
        rez(k, SB_EXEMPLU) = exemple(i)
        rez(k, SB_SISTEM) = ""
        obs = ""
        If Len(CStr(campuri(i, SablonLogica.CA_ETICHETA))) > 0 Then obs = "eticheta: " & ScurtTxt(CStr(campuri(i, SablonLogica.CA_ETICHETA)))
        If CLng(campuri(i, SablonLogica.CA_INDEX)) > 0 Then obs = obs & IIf(Len(obs) > 0, "; ", "") & "randul " & campuri(i, SablonLogica.CA_INDEX) & " din tabel"
        If CBool(campuri(i, SablonLogica.CA_FORMULA)) Then obs = obs & IIf(Len(obs) > 0, "; ", "") & "calculat (formula)"
        If CStr(campuri(i, SablonLogica.CA_TIP)) = "GOL" Then obs = obs & IIf(Len(obs) > 0, "; ", "") & "gol in exemplu"
        rez(k, SB_OBS) = obs
    Next i
    For i = 1 To nEtichete
        k = k + 1
        rez(k, SB_SABLON) = nume
        rez(k, SB_TIP) = TIP_ETICHETA
        rez(k, SB_FOAIE) = foaie
        rez(k, SB_CELULA) = SablonLogica.Adresa(CLng(etichete(i, SablonLogica.ET_RAND)), CLng(etichete(i, SablonLogica.ET_COL)))
        rez(k, SB_NUME) = CStr(etichete(i, SablonLogica.ET_TEXT))
        rez(k, SB_EXEMPLU) = ""
        rez(k, SB_SISTEM) = ""
        rez(k, SB_OBS) = ""
    Next i

    ecran = Application.ScreenUpdating
    Application.ScreenUpdating = False
    If n > 0 Then ws.Range(ws.Cells(RAND_CAP_SAB + 1, 1), ws.Cells(RAND_CAP_SAB + n, SB_NR_COL)).ClearContents
    ws.Range(ws.Cells(RAND_CAP_SAB + 1, 1), ws.Cells(RAND_CAP_SAB + total, SB_NR_COL)).NumberFormat = "@"
    ws.Cells(RAND_CAP_SAB + 1, 1).Resize(total, SB_NR_COL).Value = rez
    Application.ScreenUpdating = ecran
End Sub

' Randurile foii (fara cap), toate coloanele. False daca foaia lipseste sau e goala.
' Numele formularelor invatate, pentru mesaje.
Private Function NumeSabloane(ByRef D As Variant, ByVal n As Long) As String
    Dim r As Long

    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_SABLON Then
            NumeSabloane = NumeSabloane & IIf(Len(NumeSabloane) > 0, ", ", "") & Trim$(CStr(D(r, SB_SABLON)))
        End If
    Next r
End Function

Private Function CitesteDefinitii(ByRef D As Variant, ByRef n As Long) As Boolean
    Dim ws As Worksheet
    Dim ultim As Long
    Dim unu As Variant

    n = 0
    Set ws = Foi.FoaieDupaNume(FOAIE_SABLOANE)
    If ws Is Nothing Then Exit Function
    ultim = ws.Cells(ws.Rows.Count, SB_SABLON).End(xlUp).Row
    If ultim <= RAND_CAP_SAB Then
        CitesteDefinitii = True
        Exit Function
    End If
    D = ws.Range(ws.Cells(RAND_CAP_SAB + 1, 1), ws.Cells(ultim, SB_NR_COL)).Value
    n = ultim - RAND_CAP_SAB
    If Not IsArray(D) Then
        unu = D
        ReDim D(1 To 1, 1 To SB_NR_COL)
        D(1, 1) = unu
    End If
    CitesteDefinitii = True
End Function

Private Function NumarSabloane(ByRef D As Variant, ByVal n As Long) As Long
    Dim r As Long

    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_SABLON Then NumarSabloane = NumarSabloane + 1
    Next r
End Function

' =====================================================================
'  Interne: cautarea formularului in registru
' =====================================================================
Private Sub CautaSablon(ByVal wb As Workbook, ByRef D As Variant, ByVal n As Long)
    Dim r As Long, i As Long
    Dim sablon As String, foaie As String, sistem As String
    Dim et() As Variant, nEt As Long
    Dim ws As Worksheet
    Dim V As Variant, nR As Long, nC As Long
    Dim st As String, dif As String
    Dim nPeLoc As Long, nMutate As Long
    Dim scor As Double, celMaiBun As Double
    Dim listaFoi As Collection
    Dim f As Variant
    Dim mobil As Boolean, ptManual As Boolean, dec() As Long, nMutateCampuri As Long

    mStare = SablonLogica.REC_NU
    mProblemaJackR = ""
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_SABLON Then
            sablon = Trim$(CStr(D(r, SB_SABLON)))
            foaie = Trim$(CStr(D(r, SB_FOAIE)))
            sistem = Trim$(CStr(D(r, SB_SISTEM)))
            ptManual = (UCase$(sistem) = "PT" And (UCase$(sablon) = "PPT" Or UCase$(sablon) = "PPT_EN" Or UCase$(sablon) = "PPT_PTDE"))
            mobil = ptManual Or (StrComp(Trim$(CStr(D(r, SB_CELULA))), SablonLogica.SABLON_MOBIL, vbTextCompare) = 0)
            EticheteSablon D, n, sablon, et, nEt
            If nEt > 0 Then
                Set listaFoi = FoiDeVerificat(wb, foaie)
                For Each f In listaFoi
                    Set ws = wb.Worksheets(CStr(f))
                    ValoriFoaie ws, V, nR, nC
                    st = SablonLogica.ComparaEtichete(V, nR, nC, et, nEt, nPeLoc, nMutate, dif, mobil)
                    ' v3.85: Intercompany_EP1 si JackR_EP1 au aceleasi etichete; intercompany = Amount numar si
                    ' Net / VAT / Gross goale (oricare ar fi ordinea formularelor in foaia Sabloane)
                    If st <> SablonLogica.REC_NU Then
                        If StrComp(sablon, Binder.SABLON_INTERCOMPANY, vbTextCompare) = 0 Then
                            If Not Ep1Logica.FoaieIntercompany(V, nR, nC) Then st = SablonLogica.REC_NU
                        ElseIf StrComp(sablon, Binder.SABLON_JACKR, vbTextCompare) = 0 Then
                            If Ep1Logica.FoaieIntercompany(V, nR, nC) Then st = SablonLogica.REC_NU
                        End If
                    End If
                    If st = SablonLogica.REC_DA Then
                        If mobil Then
                            If Not SablonLogica.DecalajeEtichete(V, nR, nC, et, nEt, dec) Then ReDim dec(1 To nEt)
                        Else
                            ReDim dec(1 To nEt)          ' sablon strict: campurile din celulele invatate
                        End If
                        mStare = SablonLogica.REC_DA
                        mSablon = sablon
                        mSistem = sistem
                        mFoaie = ws.Name
                        mDiferente = ""
                        CitesteCampuri ws, D, n, sablon, et, nEt, dec, nMutateCampuri
                        If StrComp(sablon, Binder.SABLON_SPARES, vbTextCompare) = 0 Then
                            CompleteazaSubsolSpares ws
                        ElseIf StrComp(sablon, Binder.SABLON_CHARGEABLE, vbTextCompare) = 0 Then
                            CompleteazaChargeable ws
                        ElseIf StrComp(sablon, Binder.SABLON_JACKR, vbTextCompare) = 0 Then
                            CompleteazaJackR ws
                        ElseIf StrComp(sablon, Binder.SABLON_INTERCOMPANY, vbTextCompare) = 0 Then
                            CompleteazaIntercompany ws
                        ElseIf StrComp(sablon, Binder.SABLON_CONTRACTS, vbTextCompare) = 0 Then
                            CompleteazaContractsTeam ws
                        ElseIf ptManual Then
                            CitestePozitiiPt ws, V, nR, nC, et, nEt, dec
                        End If
                        If nMutateCampuri > 0 Then
                            Jurnal.Scrie "Formular", "formular " & sablon & ": " & nMutateCampuri & _
                                         " campuri citite din randuri mutate (tabel mai lung sau mai scurt)"
                        End If
                        mFoaieV = V
                        mFoaieNR = nR
                        mFoaieNC = nC
                        Exit Sub
                    ElseIf st = SablonLogica.REC_VARIANTA Then
                        scor = (nPeLoc + nMutate) / nEt
                        If scor > celMaiBun Then
                            celMaiBun = scor
                            mStare = SablonLogica.REC_VARIANTA
                            mSablon = sablon
                            mSistem = sistem
                            mFoaie = ws.Name
                            mDiferente = IIf(StrComp(ws.Name, foaie, vbTextCompare) <> 0, "foaia " & ws.Name & " (invatat: " & foaie & "); ", "") & dif
                        End If
                    End If
                Next f
            End If
        End If
    Next r
End Sub

' PPT, PPT_EN si PPT_PTDE: randurile dintre antetul tabelului si subtotal. Inserarea de materiale muta subsolul.
Private Sub CitestePozitiiPt(ByVal ws As Worksheet, ByRef v As Variant, ByVal nR As Long, ByVal nC As Long, _
                            ByRef et As Variant, ByVal nEt As Long, ByRef dec() As Long)
    Dim pozitii As Collection, rr As Variant
    Dim primul As Long, ultim As Long, reperSubsol As Long
    Dim j As Long, i As Long, camp As Variant, nume As Variant, coloane As Variant
    Dim centruAntet As String, centruPozitie As String

    If nC < 13 Then Exit Sub
    primul = 35 + SablonLogica.DecalajCamp(34, et, nEt, dec)
    reperSubsol = IIf(UCase$(mSablon) = "PPT", 39, 46)
    ultim = 37 + SablonLogica.DecalajCamp(reperSubsol, et, nEt, dec)
    If ultim > nR Then ultim = nR
    If primul < 1 Or ultim < primul Then Exit Sub
    Set pozitii = SablonLogica.RanduriMaterialePt(v, primul, ultim)
    mNrPozitiiPt = pozitii.Count
    If mNrPozitiiPt = 0 Then Exit Sub

    nume = Array("SNR-Nr.", "Menge", "Preis pro ME", "Beschreibung der Position")
    coloane = Array(4, 7, 8, 13)
    For i = 1 To mNrCamp
        For Each camp In nume
            If Left$(mCampNume(i), Len(camp) + 2) = camp & " [" Then
                mCampVal(i) = Empty
                mCampText(i) = ""
                Exit For
            End If
        Next camp
    Next i

    i = 0
    primul = CLng(pozitii(1))
    centruAntet = SablonLogica.TextAfisat(v(primul, 10), "")
    If SablonLogica.MarcajGolPt(centruAntet) Then centruAntet = ""
    For Each rr In pozitii
        i = i + 1
        For j = LBound(nume) To UBound(nume)
            PuneCampTabelPt ws, CStr(nume(j)) & " [" & i & "]", CLng(rr), CLng(coloane(j))
        Next j
        centruPozitie = SablonLogica.TextAfisat(v(CLng(rr), 10), "")
        If mPozitieCentruPtDiferit = 0 And Len(centruPozitie) > 0 And _
           Not SablonLogica.MarcajGolPt(centruPozitie) And _
           StrComp(centruAntet, centruPozitie, vbTextCompare) <> 0 Then mPozitieCentruPtDiferit = i
    Next rr
    PuneCampTabelPt ws, "Sender-CO-Objekt in der GmbH (3) [1] J35", primul, 10
    PuneCampTabelPt ws, "Empfänger CO-Objekt (beim Kunden) [1]", primul, 11
    PuneCampTabelPt ws, "L35", primul, 12
End Sub

Private Sub PuneCampTabelPt(ByVal ws As Worksheet, ByVal camp As String, ByVal rr As Long, ByVal cc As Long)
    Dim i As Long, cel As Range

    i = IndexCamp(camp)
    If i = 0 Then
        mNrCamp = mNrCamp + 1
        i = mNrCamp
        ReDim Preserve mCampNume(1 To mNrCamp)
        ReDim Preserve mCampAdr(1 To mNrCamp)
        ReDim Preserve mCampVal(1 To mNrCamp)
        ReDim Preserve mCampText(1 To mNrCamp)
        mCampNume(i) = camp
    End If
    Set cel = ws.Cells(rr, cc)
    mCampAdr(i) = SablonLogica.Adresa(rr, cc)
    mCampVal(i) = cel.Value
    mCampText(i) = TextCelula(cel)
    If SablonLogica.MarcajGolPt(mCampVal(i)) Then
        mCampVal(i) = Empty
        mCampText(i) = ""
    End If
End Sub

' Foile in care caut formularul: intai cea invatata, apoi cea activa, apoi celelalte
' vizibile (fara foile de exemplu: Beispiel, Muster, Example...).
Private Function FoiDeVerificat(ByVal wb As Workbook, ByVal foaie As String) As Collection
    Dim lista As New Collection
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(foaie)
    On Error GoTo 0
    If Not ws Is Nothing Then lista.Add ws.Name
    On Error Resume Next
    If TypeName(wb.ActiveSheet) = "Worksheet" Then
        If StrComp(wb.ActiveSheet.Name, foaie, vbTextCompare) <> 0 And Not FoaieDeExemplu(wb.ActiveSheet.Name) Then lista.Add wb.ActiveSheet.Name
    End If
    On Error GoTo 0
    For Each ws In wb.Worksheets
        If ws.Visible = XL_VIZIBILA And Not FoaieDeExemplu(ws.Name) Then
            If Not InColectie(lista, ws.Name) Then lista.Add ws.Name
        End If
    Next ws
    Set FoiDeVerificat = lista
End Function

Private Function FoaieDeExemplu(ByVal nume As String) As Boolean
    Dim n As String

    n = LCase$(nume)
    FoaieDeExemplu = (InStr(n, "beispiel") > 0 Or InStr(n, "muster") > 0 Or InStr(n, "example") > 0 Or _
                      InStr(n, "sample") > 0 Or InStr(n, "exemplu") > 0)
End Function

Private Function InColectie(ByVal c As Collection, ByVal s As String) As Boolean
    Dim x As Variant

    For Each x In c
        If StrComp(CStr(x), s, vbTextCompare) = 0 Then
            InColectie = True
            Exit Function
        End If
    Next x
End Function

Private Sub EticheteSablon(ByRef D As Variant, ByVal n As Long, ByVal sablon As String, ByRef et() As Variant, ByRef nEt As Long)
    Dim r As Long, rr As Long, cc As Long, k As Long

    nEt = 0
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_ETICHETA And StrComp(Trim$(CStr(D(r, SB_SABLON))), sablon, vbTextCompare) = 0 Then
            nEt = nEt + 1
        End If
    Next r
    If nEt = 0 Then Exit Sub
    ReDim et(1 To nEt, 1 To SablonLogica.ET_NR_COL)
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_ETICHETA And StrComp(Trim$(CStr(D(r, SB_SABLON))), sablon, vbTextCompare) = 0 Then
            If SablonLogica.CitesteAdresa(CStr(D(r, SB_CELULA)), rr, cc) Then
                k = k + 1
                et(k, SablonLogica.ET_RAND) = rr
                et(k, SablonLogica.ET_COL) = cc
                et(k, SablonLogica.ET_TEXT) = CStr(D(r, SB_NUME))
            End If
        End If
    Next r
    nEt = k
End Sub

' Valorile campurilor formularului recunoscut (din foaia lui).
Private Sub CitesteCampuri(ByVal ws As Worksheet, ByRef D As Variant, ByVal n As Long, ByVal sablon As String, _
                           ByRef et As Variant, ByVal nEt As Long, ByRef dec() As Long, ByRef nMutate As Long)
    Dim r As Long, k As Long, rr As Long, cc As Long, dr As Long
    Dim cel As Range

    k = 0
    nMutate = 0
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_CAMP And StrComp(Trim$(CStr(D(r, SB_SABLON))), sablon, vbTextCompare) = 0 Then k = k + 1
    Next r
    mNrCamp = 0
    If k = 0 Then Exit Sub
    ReDim mCampNume(1 To k)
    ReDim mCampAdr(1 To k)
    ReDim mCampVal(1 To k)
    ReDim mCampText(1 To k)
    For r = 1 To n
        If UCase$(Trim$(CStr(D(r, SB_TIP)))) = TIP_CAMP And StrComp(Trim$(CStr(D(r, SB_SABLON))), sablon, vbTextCompare) = 0 Then
            If SablonLogica.CitesteAdresa(CStr(D(r, SB_CELULA)), rr, cc) Then
                dr = SablonLogica.DecalajCamp(rr, et, nEt, dec)     ' 0 la sabloanele stricte (v3.46)
                If dr <> 0 And rr + dr >= 1 Then
                    rr = rr + dr
                    nMutate = nMutate + 1
                End If
                mNrCamp = mNrCamp + 1
                Set cel = ws.Cells(rr, cc)
                mCampNume(mNrCamp) = Trim$(CStr(D(r, SB_NUME)))
                mCampAdr(mNrCamp) = SablonLogica.Adresa(rr, cc)
                mCampVal(mNrCamp) = cel.Value
                mCampText(mNrCamp) = TextCelula(cel)
            End If
        End If
    Next r
End Sub

' Formularul Spares (v3.50): PO-ul sau General Text scrise pe langa campurile lor (de ex. PO-ul sub General Text,
' textul in randul dintre etichete) se iau de acolo, cu rand in Log; PO-ul fara prefixul "PO" ("PO: 93460" in
' SAP, ca de mana). Un PO negasit ramane gol: verificarea pasilor opreste rularea inainte de SAP.
Private Sub CompleteazaSubsolSpares(ByVal ws As Worksheet)
    Dim iPo As Long, iGt As Long, iCt As Long
    Dim rPo As Long, cPo As Long, rGt As Long, cGt As Long, rCt As Long, cCt As Long, r2 As Long
    Dim po As String, gt As String, aPo As String, aGt As String, problema As String
    Dim v As Variant

    iPo = IndexCamp("Purchase Order Number")
    iGt = IndexCamp("General Text")
    iCt = IndexCamp("Contact Name at Company")
    If iPo = 0 Or iGt = 0 Or iCt = 0 Then Exit Sub
    If Not SablonLogica.CitesteAdresa(mCampAdr(iPo), rPo, cPo) Then Exit Sub
    If Not SablonLogica.CitesteAdresa(mCampAdr(iGt), rGt, cGt) Then Exit Sub
    If Not SablonLogica.CitesteAdresa(mCampAdr(iCt), rCt, cCt) Then Exit Sub
    If Not ValoareGoala(iPo) Then po = SablonLogica.TextAfisat(mCampVal(iPo), mCampText(iPo))
    If Not ValoareGoala(iGt) Then gt = SablonLogica.TextAfisat(mCampVal(iGt), mCampText(iGt))
    If Len(po) > 0 And Ep1Logica.FaraPrefixPo(po) <> po Then
        po = Ep1Logica.FaraPrefixPo(po)
        PuneCamp iPo, po, mCampAdr(iPo)
        Jurnal.Scrie "Formular", "Spares: Purchase Order Number fara prefixul PO: " & po
    End If
    If Len(po) > 0 And Len(gt) > 0 Then Exit Sub

    On Error GoTo Esec
    r2 = rGt + 4
    v = ws.Range(ws.Cells(1, 1), ws.Cells(r2, cCt + 5)).Value          ' pana la H (campurile in C)
    v(rPo, cPo) = Empty                                                  ' celulele invatate nu sunt "pe langa"
    v(rGt, cGt) = Empty
    problema = Ep1Logica.CautaSubsol(v, rCt, r2, cCt, cCt + 5, rCt, po, gt, aPo, aGt)
    If Len(aPo) > 0 Then
        Jurnal.Scrie "Formular", "Spares: Purchase Order Number gol in " & mCampAdr(iPo) & ": l-am luat din " & aPo & " (" & po & ")"
        PuneCamp iPo, po, aPo
    End If
    If Len(aGt) > 0 Then
        Jurnal.Scrie "Formular", "Spares: General Text gol in " & mCampAdr(iGt) & ": l-am luat din " & aGt
        PuneCamp iGt, gt, aGt
    End If
    If Len(problema) > 0 Then Jurnal.Scrie "Formular", "Spares: " & problema
    Exit Sub
Esec:
    Jurnal.Scrie "Formular", "Spares: nu am putut cauta PO / General Text in subsol: " & Err.Description
End Sub

' Formularul JackR_EP1 (v3.73, VO Invoice Request Form): moneda ca cod de 3 litere (simbolul lire / euro / dolar
' -> GBP / EUR / USD), PO-ul din Contact Name/Reference No (C19, "FAO ... / Purchase Order: <nr>"; gol = Flux il
' cere inainte de SAP) si foaia Credit: daca doar ea e completata (credit note) sau sunt completate amandoua,
' ProblemaJackR opreste rularea inainte de SAP.
Private Sub CompleteazaJackR(ByVal ws As Worksheet)
    Dim i As Long
    Dim cod As String, po As String, simbol As String

    On Error GoTo Esec
    i = IndexCamp("Currency")
    If i > 0 Then
        simbol = TextCamp("Currency")
        cod = Ep1Logica.CodMoneda(simbol)
        If Len(cod) > 0 And StrComp(cod, Trim$(simbol), vbBinaryCompare) <> 0 Then
            Jurnal.Scrie "Formular", "JackR_EP1: moneda '" & simbol & "' -> " & cod
            PuneCamp i, cod, mCampAdr(i)
        End If
    End If
    i = IndexCamp("Purchase Order Number")
    If i > 0 Then
        po = Ep1Logica.ExtragePoChargeable(TextCamp("Contact Name at Company"))
        PuneCamp i, po, mCampAdr(i)
        If Len(po) > 0 Then Jurnal.Scrie "Formular", "JackR_EP1: PO din " & mCampAdr(i) & ": " & po
    End If

    VerificaFoiInvoiceCredit ws
    Exit Sub
Esec:
    Jurnal.Scrie "Formular", "JackR_EP1: nu am putut verifica foile Invoice / Credit: " & Err.Description
End Sub

' JackR_EP1 si ContractsTeam_EP1 (v3.96): daca doar foaia Credit e completata (credit note) sau sunt completate
' amandoua, ProblemaJackR opreste rularea inainte de SAP.
Private Sub VerificaFoiInvoiceCredit(ByVal ws As Worksheet)
    Dim wsAlta As Worksheet
    Dim invoice As Boolean, credit As Boolean

    invoice = BinderLogica.FoaieJackRCompletata(ws.Range("A1:C60").Value)
    For Each wsAlta In ws.Parent.Worksheets
        If StrComp(wsAlta.Name, ws.Name, vbTextCompare) <> 0 And InStr(1, wsAlta.Name, "credit", vbTextCompare) > 0 Then
            If BinderLogica.FoaieJackRCompletata(wsAlta.Range("A1:C60").Value) Then credit = True
        End If
    Next wsAlta
    If credit And Not invoice Then
        mProblemaJackR = "Formularul " & mSablon & " are completata doar foaia Credit: e un credit note (F-27), inca neautomatizat " & _
                         "pe EP1. Fa-l de mana (si binder-ul)."
    ElseIf credit Then
        mProblemaJackR = "Formularul " & mSablon & " are completate si foaia Invoice, si foaia Credit: nu stiu ce document sa fac. Fa-l de mana."
    End If
End Sub

' ContractsTeam_EP1 (v3.96, cererea utilizatorului din 01.12.2026): C20 si C24 au de obicei textul din template
' ("GB 1222100065/IE 1222100067", "<lira> or <euro>"), deci moneda vine din semnul sumelor Net / VAT / Gross (formatul
' celulei, apoi textul afisat, apoi C24), iar contul G/L din moneda (Ep1Logica.ContGlContractsTeam). Fara PO: Text din
' F-22 si sfarsitul corespondentei = Any other details (C41). Moneda necunoscuta, C41 gol sau foaia Credit completata ->
' ProblemaJackR opreste rularea inainte de SAP.
Private Sub CompleteazaContractsTeam(ByVal ws As Worksheet)
    Dim i As Long
    Dim nume As Variant
    Dim cod As String, cont As String, adr As String, sursa As String, fmt As String

    On Error GoTo Esec
    For Each nume In Array("Net", "VAT", "Gross")
        i = IndexCamp(CStr(nume))
        If i > 0 And Len(cod) = 0 Then
            If Len(mCampAdr(i)) > 0 Then
                fmt = ws.Range(mCampAdr(i)).NumberFormat
                cod = Ep1Logica.MonedaDinFormat(fmt)
                If Len(cod) = 0 Then cod = Ep1Logica.MonedaDinSuma(mCampText(i))
                If Len(cod) > 0 Then sursa = CStr(nume) & " (" & mCampAdr(i) & ")"
            End If
        End If
    Next nume
    If Len(cod) = 0 Then
        cod = Ep1Logica.CodMoneda(TextCamp("Currency"))
        If Len(cod) > 0 Then sursa = "Amount (" & AdresaCamp("Currency") & ")"
    End If
    If Len(cod) = 0 Then
        mProblemaJackR = "ContractsTeam_EP1: nu vad semnul monedei (lira sau euro) la Net / VAT / Gross (" & AdresaCamp("Net") & _
                         ":" & AdresaCamp("Gross") & ") si nici in Amount ('" & TextCamp("Currency") & "'). Fa factura de mana."
        Exit Sub
    End If
    i = IndexCamp("Currency")
    If i > 0 Then
        adr = mCampAdr(i)
        PuneCamp i, cod, adr
    End If
    cont = Ep1Logica.ContGlContractsTeam(cod)
    If Len(cont) = 0 Then
        mProblemaJackR = "ContractsTeam_EP1: moneda " & cod & " (din " & sursa & ") nu are cont G/L stabilit " & _
                         "(lira = 1222100065, euro = 1222100067). Fa factura de mana."
        Exit Sub
    End If
    i = IndexCamp("General Ledger Code")
    If i > 0 Then
        adr = mCampAdr(i)
        PuneCamp i, cont, adr
    End If
    Jurnal.Scrie "Formular", "ContractsTeam_EP1: moneda " & cod & " (din " & sursa & ") -> cont G/L " & cont
    If Len(Trim$(TextCamp("Any Other Details"))) = 0 Then
        mProblemaJackR = "ContractsTeam_EP1: Any other details (" & AdresaCamp("Any Other Details") & ") e gol: robotul il scrie la " & _
                         "Text in F-22 si in textul de corespondenta. Completeaza-l sau fa factura de mana."
        Exit Sub
    End If
    VerificaFoiInvoiceCredit ws
    Exit Sub
Esec:
    mProblemaJackR = "ContractsTeam_EP1: nu am putut verifica formularul: " & Err.Description
End Sub

' Formularul Intercompany_EP1 (v3.85, HC Central Charge, fara TVA): suma din Amount (C24) devine Net si Gross, VAT 0,
' moneda din formatul celulei sumei (simbolul lire / euro / dolar sau codul; altfel din textul afisat). PO-ul ramane
' gol: Flux il pune din Description-ul tichetului (randul cu textul din C3) sau il cere. Foaia Credit completata, o
' suma care nu e numar pozitiv sau o moneda necunoscuta -> ProblemaJackR opreste rularea inainte de SAP.
Private Sub CompleteazaIntercompany(ByVal ws As Worksheet)
    Dim i As Long, iSuma As Long
    Dim suma As Variant
    Dim cod As String, fmt As String, adr As String
    Dim wsAlta As Worksheet

    mRandDescriereIc = ""
    On Error GoTo Esec
    i = IndexCamp("Purchase Order Number")
    If i > 0 Then PuneCamp i, "", mCampAdr(i)
    iSuma = IndexCamp("Amount")
    If iSuma = 0 Then
        mProblemaJackR = "Intercompany_EP1: lipseste campul Amount din foaia Sabloane."
        Exit Sub
    End If
    adr = mCampAdr(iSuma)
    suma = mCampVal(iSuma)
    If IsError(suma) Or IsEmpty(suma) Or VarType(suma) = vbString Then
        mProblemaJackR = "Intercompany_EP1: Amount (" & adr & ") nu e o suma: '" & mCampText(iSuma) & "'."
        Exit Sub
    End If
    If Not IsNumeric(suma) Then
        mProblemaJackR = "Intercompany_EP1: Amount (" & adr & ") nu e o suma: '" & mCampText(iSuma) & "'."
        Exit Sub
    End If
    If CDbl(suma) <= 0 Then
        mProblemaJackR = "Intercompany_EP1: Amount (" & adr & ") este " & CStr(suma) & ": factura cere o suma pozitiva " & _
                         "(credit note-ul nu e automatizat). Fa-l de mana."
        Exit Sub
    End If
    fmt = ws.Range(adr).NumberFormat
    cod = Ep1Logica.MonedaDinFormat(fmt)
    If Len(cod) = 0 Then cod = Ep1Logica.MonedaDinSuma(mCampText(iSuma))
    i = IndexCamp("Currency")
    If i > 0 Then PuneCamp i, cod, adr
    If Len(cod) = 0 Then
        mProblemaJackR = "Intercompany_EP1: nu vad moneda sumei din " & adr & " (formatul celulei: '" & fmt & _
                         "'). Pune simbolul monedei in formatul celulei sau fa factura de mana."
        Exit Sub
    End If
    i = IndexCamp("Net")
    If i > 0 Then PuneNumar i, CDbl(suma)
    i = IndexCamp("Gross")
    If i > 0 Then PuneNumar i, CDbl(suma)
    i = IndexCamp("VAT")
    If i > 0 Then PuneNumar i, 0
    Jurnal.Scrie "Formular", "Intercompany_EP1: Amount " & CStr(suma) & " " & cod & " (" & adr & ") -> Net = Gross, VAT 0"

    For Each wsAlta In ws.Parent.Worksheets
        If StrComp(wsAlta.Name, ws.Name, vbTextCompare) <> 0 And InStr(1, wsAlta.Name, "credit", vbTextCompare) > 0 Then
            If BinderLogica.FoaieJackRCompletata(wsAlta.Range("A1:C60").Value) Then
                mProblemaJackR = "Formularul Intercompany_EP1 are completata si foaia Credit: nu stiu ce document sa fac. Fa-l de mana."
            End If
        End If
    Next wsAlta
    If Len(mProblemaJackR) = 0 Then
        If Binder.ZonaCapturiiIntercompany(ws, AdresaCamp("Text Description [1]")) Is Nothing Then
            mProblemaJackR = "Intercompany_EP1: lipseste captura tabelului din Text/description (" & ws.Parent.Name & ", " & ws.Name & ")."
        End If
    End If
    Exit Sub
Esec:
    mProblemaJackR = "Intercompany_EP1: nu am putut verifica formularul: " & Err.Description
End Sub

' JackR_EP1 (v3.73), Intercompany_EP1 (v3.85) si ContractsTeam_EP1 (v3.96): de ce formularul nu poate merge in SAP
' ("" = poate): doar foaia
' Credit completata, ambele foi, moneda necunoscuta sau Net + VAT diferit de Gross (la intercompany: suma nevalida).
Public Function ProblemaJackR() As String
    Dim net As Variant, vat As Variant, gross As Variant
    Dim moneda As String

    If Not EsteJackR() And Not EsteIntercompany() And Not EsteContractsTeam() Then Exit Function
    If Len(mProblemaJackR) > 0 Then
        ProblemaJackR = mProblemaJackR
        Exit Function
    End If
    moneda = TextCamp("Currency")
    If Len(Ep1Logica.CodMoneda(moneda)) = 0 Then
        ProblemaJackR = mSablon & ": moneda din formular ('" & moneda & "', celula " & AdresaCamp("Currency") & _
                        ") nu e lire, euro, dolar sau un cod de 3 litere (GBP, EUR, USD)."
        Exit Function
    End If
    net = ValoareFormular("Net")
    vat = ValoareFormular("VAT")
    gross = ValoareFormular("Gross")
    If IsNumeric(net) And IsNumeric(vat) And IsNumeric(gross) And Not IsEmpty(net) And Not IsEmpty(vat) And Not IsEmpty(gross) Then
        If Not Ep1Logica.SumeCorecte(CDbl(net), CDbl(vat), CDbl(gross)) Then
            ProblemaJackR = mSablon & ": Net + VAT nu da Gross (" & CStr(net) & " + " & CStr(vat) & " <> " & CStr(gross) & _
                            "). Verifica formularul."
        End If
    End If
End Function

' Formularul Chargeable (v3.57): daca Contact / Text Description / SAP Text / SAP Code nu sunt exact pe celula
' invatata, cauta in celulele alaturate (D..J); apoi extrage PO-ul din Text Description in Purchase Order Number
' (gol = Flux il cere utilizatorului prin InputBox inainte de SAP).
Private Sub CompleteazaChargeable(ByVal ws As Worksheet)
    Dim iCt As Long, iDesc As Long, iSap As Long, iCod As Long, iPo As Long
    Dim rCt As Long, cCt As Long, rDesc As Long, cDesc As Long, rSap As Long, cSap As Long, rMax As Long
    Dim val As String, adr As String, desc As String, po As String
    Dim v As Variant

    iCt = IndexCamp("Contact Name at Company")
    iDesc = IndexCamp("Text Description")
    iSap = IndexCamp("SAP Text")
    iCod = IndexCamp("SAP Code")
    iPo = IndexCamp("Purchase Order Number")
    If iDesc = 0 Or iPo = 0 Then Exit Sub

    On Error GoTo Esec
    rMax = 65
    If iSap > 0 Then
        If SablonLogica.CitesteAdresa(mCampAdr(iSap), rSap, cSap) Then
            If rSap + 4 > rMax Then rMax = rSap + 4
        End If
    End If
    If SablonLogica.CitesteAdresa(mCampAdr(iDesc), rDesc, cDesc) Then
        If rDesc + 6 > rMax Then rMax = rDesc + 6
    End If
    v = ws.Range(ws.Cells(1, 1), ws.Cells(rMax, 10)).Value

    If iCt > 0 Then
        If ValoareGoala(iCt) And SablonLogica.CitesteAdresa(mCampAdr(iCt), rCt, cCt) Then
            val = Ep1Logica.CautaCampChargeable(v, rCt, rCt, 4, 10, adr)
            If Len(val) > 0 Then
                Jurnal.Scrie "Formular", "Chargeable: Contact gol in " & mCampAdr(iCt) & ": l-am luat din " & adr
                PuneCamp iCt, val, adr
            End If
        End If
    End If
    If ValoareGoala(iDesc) And rDesc > 0 Then
        val = Ep1Logica.CautaCampChargeable(v, rDesc, rDesc + 4, 4, 10, adr)
        If Len(val) > 0 Then
            Jurnal.Scrie "Formular", "Chargeable: Text Description gol in " & mCampAdr(iDesc) & ": l-am luat din " & adr
            PuneCamp iDesc, val, adr
        End If
    End If
    If iSap > 0 And rSap > 0 Then
        cSap = 5
        If ValoareGoala(iSap) Then
            val = Ep1Logica.CautaCampChargeable(v, rSap, rSap + 1, 4, 10, adr)
            If Len(val) > 0 Then
                Jurnal.Scrie "Formular", "Chargeable: SAP Text gol in " & mCampAdr(iSap) & ": l-am luat din " & adr
                PuneCamp iSap, val, adr
                Call SablonLogica.CitesteAdresa(adr, rCt, cSap)
            End If
        End If
        If iCod > 0 Then
            If ValoareGoala(iCod) Or StrComp(mCampAdr(iCod), mCampAdr(iSap), vbTextCompare) = 0 Then
                If cSap < 5 Then cSap = 5
                val = Ep1Logica.CautaCampChargeable(v, rSap, rSap, cSap + 1, 10, adr)
                If Len(val) > 0 Then
                    Jurnal.Scrie "Formular", "Chargeable: SAP Code gol in " & mCampAdr(iCod) & ": l-am luat din " & adr
                    PuneCamp iCod, val, adr
                ElseIf StrComp(mCampAdr(iCod), mCampAdr(iSap), vbTextCompare) = 0 Then
                    PuneCamp iCod, "", mCampAdr(iCod)
                End If
            End If
        End If
    End If

    If Not ValoareGoala(iDesc) Then desc = SablonLogica.TextAfisat(mCampVal(iDesc), mCampText(iDesc))
    po = Ep1Logica.ExtragePoChargeable(desc)
    PuneCamp iPo, po, mCampAdr(iDesc)
    If Len(po) > 0 Then
        Jurnal.Scrie "Formular", "Chargeable: PO extras din " & mCampAdr(iDesc) & ": " & po
    Else
        Jurnal.Scrie "Formular", "Chargeable: nu gasesc PO in " & mCampAdr(iDesc) & " (" & Left$(desc, 80) & "): il cer inainte de SAP"
    End If
    Exit Sub
Esec:
    Jurnal.Scrie "Formular", "Chargeable: nu am putut completa campurile: " & Err.Description
End Sub

Private Sub PuneCamp(ByVal i As Long, ByVal valoare As String, ByVal adr As String)
    mCampVal(i) = valoare
    mCampText(i) = valoare
    mCampAdr(i) = adr
End Sub

' Un numar (v3.85, intercompany: Net / Gross = Amount, VAT 0): textul gol, ca formatarea sa plece de la numar.
Private Sub PuneNumar(ByVal i As Long, ByVal x As Double)
    mCampVal(i) = x
    mCampText(i) = ""
End Sub

Private Function TextCelula(ByVal cel As Range) As String
    On Error Resume Next
    TextCelula = CStr(cel.Text)
End Function

' Valorile foii, de la A1 (cel mult MAX_RANDURI x MAX_COLOANE).
Private Sub ValoriFoaie(ByVal ws As Worksheet, ByRef V As Variant, ByRef nR As Long, ByRef nC As Long)
    Dim ur As Range
    Dim unu As Variant

    Set ur = ws.UsedRange
    nR = ur.Row + ur.Rows.Count - 1
    nC = ur.Column + ur.Columns.Count - 1
    If nR > MAX_RANDURI Then nR = MAX_RANDURI
    If nC > MAX_COLOANE Then nC = MAX_COLOANE
    If nR < 1 Then nR = 1
    If nC < 1 Then nC = 1
    V = ws.Range(ws.Cells(1, 1), ws.Cells(nR, nC)).Value
    If Not IsArray(V) Then
        unu = V
        ReDim V(1 To 1, 1 To 1)
        V(1, 1) = unu
    End If
End Sub

' Tot ce trebuie la invatare: valori, formule, blocari, validari, ingrosari, imbinari.
Private Sub CitesteFoaiaComplet(ByVal ws As Worksheet, ByRef V As Variant, ByRef F As Variant, ByRef B As Variant, _
                                ByRef DV As Variant, ByRef G As Variant, ByRef AR As Variant, ByRef AC As Variant, _
                                ByRef nR As Long, ByRef nC As Long)
    Dim ur As Range, zona As Range, zv As Range, cel As Range
    Dim fo As Variant, unu As Variant
    Dim r As Long, c As Long, t As Long
    Dim f1() As Variant, b1() As Variant, dv1() As Variant, g1() As Variant, ar1() As Variant, ac1() As Variant

    Set ur = ws.UsedRange
    nR = ur.Row + ur.Rows.Count - 1
    nC = ur.Column + ur.Columns.Count - 1
    If nR > MAX_RANDURI_INVATARE Then nR = MAX_RANDURI_INVATARE
    If nC > MAX_COLOANE_INVATARE Then nC = MAX_COLOANE_INVATARE
    If nR < 2 Then nR = 2
    If nC < 2 Then nC = 2
    Set zona = ws.Range(ws.Cells(1, 1), ws.Cells(nR, nC))
    V = zona.Value
    fo = zona.Formula

    ReDim f1(1 To nR, 1 To nC)
    ReDim b1(1 To nR, 1 To nC)
    ReDim dv1(1 To nR, 1 To nC)
    ReDim g1(1 To nR, 1 To nC)
    ReDim ar1(1 To nR, 1 To nC)
    ReDim ac1(1 To nR, 1 To nC)
    For r = 1 To nR
        For c = 1 To nC
            Set cel = ws.Cells(r, c)
            f1(r, c) = (Left$(CStr(fo(r, c)), 1) = "=")
            b1(r, c) = (cel.Locked = True)
            g1(r, c) = (cel.Font.Bold = True)
            dv1(r, c) = False
            If cel.MergeCells Then
                ar1(r, c) = cel.MergeArea.Row
                ac1(r, c) = cel.MergeArea.Column
            Else
                ar1(r, c) = r
                ac1(r, c) = c
            End If
        Next c
    Next r

    ' celulele cu validare (lista, data, numar, lungime): de completat
    On Error Resume Next
    Set zv = zona.SpecialCells(XL_VALIDARI)
    On Error GoTo 0
    If Not zv Is Nothing Then
        For Each cel In zv.Cells
            If cel.Row <= nR And cel.Column <= nC Then
                t = -1
                On Error Resume Next
                t = cel.Validation.Type
                On Error GoTo 0
                If t >= 1 And t <= 6 Then dv1(cel.Row, cel.Column) = True
            End If
        Next cel
    End If
    F = f1
    B = b1
    DV = dv1
    G = g1
    AR = ar1
    AC = ac1
End Sub

' =====================================================================
'  Interne: deschiderea fisierului, fara sa deranjeze
' =====================================================================
Private Function DeschideRegistru(ByVal cale As String, ByRef alMeu As Boolean) As Workbook
    Dim wb As Workbook
    Dim ev As Boolean, al As Boolean, ecran As Boolean
    Dim nrErr As Long, descr As String

    alMeu = False
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, cale, vbTextCompare) = 0 Then
            Set DeschideRegistru = wb               ' deschis deja de utilizator: il las deschis
            Exit Function
        End If
    Next wb

    ev = Application.EnableEvents
    al = Application.DisplayAlerts
    ecran = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    On Error GoTo Eroare
    Set wb = Application.Workbooks.Open(Filename:=cale, UpdateLinks:=0, ReadOnly:=True, _
                                        IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
    On Error Resume Next
    wb.Windows(1).Visible = False
    ActiveazaInapoi
    On Error GoTo 0
    alMeu = True
    Application.EnableEvents = ev
    Application.DisplayAlerts = al
    Application.ScreenUpdating = ecran
    Set DeschideRegistru = wb
    Exit Function

Eroare:
    nrErr = Err.Number: descr = Err.Description
    Application.EnableEvents = ev
    Application.DisplayAlerts = al
    Application.ScreenUpdating = ecran
    Err.Raise ERR_CONFIG, "Sabloane", "Nu pot deschide " & cale & ": " & descr
End Function

Private Sub InchideRegistru(ByVal wb As Workbook)
    Dim ev As Boolean, al As Boolean

    If wb Is Nothing Then Exit Sub
    ev = Application.EnableEvents
    al = Application.DisplayAlerts
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Close SaveChanges:=False
    ActiveazaInapoi
    On Error GoTo 0
    Application.EnableEvents = ev
    Application.DisplayAlerts = al
End Sub

' Dupa deschiderea / inchiderea unui formular: Robot SAP in fata; v4.04, pentru SENTRY (RecunoasteInFundal): registrul la
' care lucrai.
Private Sub ActiveazaInapoi()
    On Error Resume Next
    If mInFundal And Not mActivFundal Is Nothing Then
        mActivFundal.Activate
    Else
        ThisWorkbook.Activate
    End If
End Sub

' =====================================================================
'  Interne: diverse
' =====================================================================
Private Sub Reseteaza()
    mCheie = ""
    mCale = ""
    mStare = SablonLogica.REC_NU
    mSablon = ""
    mSistem = ""
    mFoaie = ""
    mDiferente = ""
    mMotiv = ""
    mNrCamp = 0
    mFoaieV = Empty
    mFoaieNR = 0
    mFoaieNC = 0
    mNrPozitiiPt = 0
    mPozitieCentruPtDiferit = 0
    mRandDescriereIc = ""
    mPoLipsaPtAcceptat = False
    mScbGriPt = False
End Sub

' cale|data|marime ("" daca fisierul nu exista)
Private Function CheieFisier(ByVal cale As String) As String
    On Error GoTo Gata
    If Len(cale) = 0 Then Exit Function
    If Len(Dir(cale)) = 0 Then Exit Function
    CheieFisier = LCase$(cale) & "|" & Format$(FileDateTime(cale), "yyyymmddhhnnss") & "|" & FileLen(cale)
Gata:
End Function

' Fisierul de intrare ales acum in Panou (fara eroare; motivul in "motiv").
Private Function CaleCurenta(ByRef motiv As String) As String
    Dim nrErr As Long

    On Error Resume Next
    CaleCurenta = Fisier.CaleIntrare()
    nrErr = Err.Number
    motiv = Err.Description
    On Error GoTo 0
    If nrErr <> 0 Then
        CaleCurenta = ""
        If Len(motiv) = 0 Then motiv = "Nu am niciun fisier de intrare."
        motiv = motiv & vbCrLf & "Alege intai fisierul in Panou (Aleg eu fisierul)."
    End If
End Function

Private Function IndexCamp(ByVal nume As String) As Long
    Dim i As Long

    nume = Trim$(nume)
    For i = 1 To mNrCamp
        If StrComp(mCampNume(i), nume, vbTextCompare) = 0 Then
            IndexCamp = i
            Exit Function
        End If
    Next i
End Function

' Valoarea unui {F:...}: un camp invatat (dupa nume); o celula a foii formularului, dupa adresa
' (de ex. L35, cand nu e camp invatat: in unele formulare K35:L35 sunt o singura celula, in altele
' doua); sau mai multe legate cu + ("Empfänger CO-Objekt (beim Kunden) [1]+L35"): textele lor,
' cu un spatiu intre ele, fara cele goale. False = nu exista.
Private Function ValoareCamp(ByVal camp As String, ByRef val As Variant, ByRef text As String, ByRef adr As String) As Boolean
    Dim i As Long, k As Long, rr As Long, cc As Long
    Dim parti() As String
    Dim v As Variant
    Dim t As String, a As String, bucata As String, tot As String

    val = Empty
    text = ""
    adr = ""
    i = IndexCamp(camp)
    If i > 0 Then
        val = mCampVal(i)
        text = mCampText(i)
        adr = mCampAdr(i)
        ValoareCamp = True
        Exit Function
    End If
    If InStr(camp, "+") > 0 Then
        parti = Split(camp, "+")
        For k = LBound(parti) To UBound(parti)
            If InStr(parti(k), "+") > 0 Then Exit Function
            If Not ValoareCamp(Trim$(parti(k)), v, t, a) Then Exit Function
            If Not IsError(v) Then
                bucata = SablonLogica.TextSimplu(v, t)
                If Len(bucata) > 0 Then tot = tot & IIf(Len(tot) > 0, " ", "") & bucata
            End If
            adr = adr & IIf(Len(adr) > 0, "+", "") & a
        Next k
        val = tot
        text = tot
        ValoareCamp = True
        Exit Function
    End If
    If mFoaieNR = 0 Then Exit Function
    If Not SablonLogica.CitesteAdresa(camp, rr, cc) Then Exit Function
    adr = SablonLogica.Adresa(rr, cc)
    If rr <= mFoaieNR And cc <= mFoaieNC Then val = mFoaieV(rr, cc)
    If IsError(val) Then
        text = ""
    ElseIf Not IsEmpty(val) Then
        text = CStr(val)
    End If
    ValoareCamp = True
End Function

Private Function EsteGoala(ByVal val As Variant, ByVal text As String) As Boolean
    If IsError(val) Then
        EsteGoala = True
    Else
        EsteGoala = (Len(SablonLogica.TextAfisat(val, text)) = 0)
    End If
End Function

Private Function ValoareGoala(ByVal i As Long) As Boolean
    If IsError(mCampVal(i)) Then
        ValoareGoala = True
    Else
        ValoareGoala = (Len(SablonLogica.TextAfisat(mCampVal(i), mCampText(i))) = 0)
    End If
End Function

' Primele cateva valori completate (pentru mesaje).
Private Function RezumatValori(ByVal maxim As Long) As String
    Dim i As Long, k As Long
    Dim s As String

    For i = 1 To mNrCamp
        If Not ValoareGoala(i) Then
            k = k + 1
            If k > maxim Then
                s = s & "  ..." & vbCrLf
                Exit For
            End If
            s = s & "  " & mCampNume(i) & " = " & ScurtTxt(SablonLogica.TextAfisat(mCampVal(i), mCampText(i))) & vbCrLf
        End If
    Next i
    RezumatValori = s
End Function

Private Function ScurtTxt(ByVal s As String) As String
    s = Replace(Replace(s, vbCr, " "), vbLf, " ")
    If Len(s) > 50 Then s = Left$(s, 47) & "..."
    ScurtTxt = s
End Function

' Foaia principala a formularului: cea activa, daca nu e o foaie de exemplu.
Private Function AlegeFoaia(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    Dim implicit As String, lista As String, r As String

    On Error Resume Next
    If TypeName(wb.ActiveSheet) = "Worksheet" Then
        If wb.ActiveSheet.Visible = XL_VIZIBILA And Not FoaieDeExemplu(wb.ActiveSheet.Name) Then implicit = wb.ActiveSheet.Name
    End If
    On Error GoTo 0
    For Each ws In wb.Worksheets
        If ws.Visible = XL_VIZIBILA Then
            lista = lista & IIf(Len(lista) > 0, ", ", "") & ws.Name
            If Len(implicit) = 0 And Not FoaieDeExemplu(ws.Name) Then implicit = ws.Name
        End If
    Next ws
    r = Trim$(InputBox("Din ce foaie citesc formularul?" & vbCrLf & vbCrLf & "Foile vizibile: " & lista, _
                       "Robot SAP - invata formularul", implicit))
    If Len(r) = 0 Then Exit Function
    On Error Resume Next
    Set ws = Nothing
    Set ws = wb.Worksheets(r)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Nu exista foaia '" & r & "'. Foile: " & lista, vbExclamation, "Robot SAP"
        Exit Function
    End If
    AlegeFoaia = ws.Name
End Function

Private Function NumeImplicit(ByVal variantaDe As String, ByVal foaie As String) As String
    Dim activ As String

    If Len(variantaDe) > 0 Then
        NumeImplicit = variantaDe
        Exit Function
    End If
    activ = Setari.ProfilActivSigur()
    If Len(activ) > 0 And Not SistemDeBaza(activ) Then
        NumeImplicit = activ
    Else
        NumeImplicit = "FORMULAR"
    End If
End Function

Private Function SistemImplicit(ByVal nume As String, ByVal sistemVariantei As String) As String
    Dim activ As String

    If Len(sistemVariantei) > 0 Then
        SistemImplicit = sistemVariantei
    ElseIf ProfilExista(nume) Then
        SistemImplicit = nume
    Else
        activ = Setari.ProfilActivSigur()
        If Len(activ) > 0 And Not SistemDeBaza(activ) Then
            SistemImplicit = activ
        Else
            SistemImplicit = nume
        End If
    End If
End Function

' Sistemul de baza (S4, fost S4HANA; R3, scos) nu e numele unui formular.
Private Function SistemDeBaza(ByVal sistem As String) As Boolean
    SistemDeBaza = (StrComp(sistem, "S4", vbTextCompare) = 0 Or StrComp(sistem, "S4HANA", vbTextCompare) = 0 Or _
                    StrComp(sistem, "R3", vbTextCompare) = 0)
End Function

Private Function NumeInvalid(ByVal nume As String) As String
    Dim i As Long, ch As String

    If Len(nume) > 30 Then
        NumeInvalid = "Numele formularului are cel mult 30 de caractere."
        Exit Function
    End If
    For i = 1 To Len(nume)
        ch = Mid$(nume, i, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_" Or ch = "-") Then
            NumeInvalid = "Numele formularului poate avea doar litere, cifre, _ si - (fara spatii sau diacritice)."
            Exit Function
        End If
    Next i
End Function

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

' Campurile {F:...} folosite de pasii activi ai unui sistem (despartite prin vbLf).
Private Function CampuriFolositeDeSistem(ByVal sistem As String, ByRef nPasi As Long) As String
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long
    Dim text As String

    Set ws = Foi.FoaieDupaNume(Setari.NumeFoaiePasi(sistem))
    If ws Is Nothing Then Exit Function
    On Error GoTo Gata
    v = EditorPasi.CitestePasi(ws)
    For r = 1 To UBound(v, 1)
        If EditorPasi.EsteActiv(v, r) Then
            nPasi = nPasi + 1
            text = text & vbLf & CStr(v(r, P_VAL))
        End If
    Next r
    CampuriFolositeDeSistem = SablonLogica.CampuriDinText(text)
Gata:
End Function

' Care din campurile folosite nu exista printre cele invatate acum.
Private Function CampuriLipsa(ByVal folosite As String, ByRef campuri As Variant, ByVal nCampuri As Long) As String
    Dim nume() As String
    Dim k As Long, i As Long
    Dim gasit As Boolean

    nume = Split(folosite, vbLf)
    For k = LBound(nume) To UBound(nume)
        gasit = False
        For i = 1 To nCampuri
            If StrComp(CStr(campuri(i, SablonLogica.CA_NUME)), nume(k), vbTextCompare) = 0 Then
                gasit = True
                Exit For
            End If
        Next i
        If Not gasit Then CampuriLipsa = CampuriLipsa & "  - " & nume(k) & vbCrLf
    Next k
End Function

Private Function CampuriNumar(ByVal lista As String) As Long
    If Len(lista) > 0 Then CampuriNumar = UBound(Split(lista, vbLf)) + 1
End Function
