Attribute VB_Name = "Setari"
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
'  Setari - citeste foaia "Config" si stie ce sistem SAP este activ.
'
'  Foaia Config (capul de tabel pe randul 6):
'     Cheie | Comun | S4 | PT | ... | Explicatie
'  - Comun = valoarea pentru toate sistemele.
'  - O valoare scrisa in coloana unui sistem o inlocuieste pe cea din
'    Comun, doar pentru acel sistem. Gol = se foloseste Comun.
'  - Randurile care incep cu un patratel sunt titluri de sectiune.
'  - Un sistem nou = o coloana noua aici + o foaie Pasi_<nume>
'    (butonul "+ Sistem nou" din Panou le face pe amandoua).
'
'  Valorile se citesc o singura data intr-un dictionar (cache), golit
'  automat cand se modifica foaia Config (vezi ThisWorkbook).
' =====================================================================

Public Const FOAIE_CONFIG As String = "Config"
Public Const RAND_CAP_CONFIG As Long = 6
Public Const COL_CHEIE As Long = 1
Public Const COL_COMUN As Long = 2
Public Const PREFIX_PASI As String = "Pasi_"
Public Const PROFILE_INITIALE As String = "S4"

' Sectiunile din Config (in ordinea in care apar)
Public Const S_SISTEM As String = "SISTEM SAP"
Public Const S_FERESTRE As String = "FERESTRE SAP"
Public Const S_TIMPI As String = "TIMPI DE ASTEPTARE"
Public Const S_RULARE As String = "MOD DE RULARE"
Public Const S_FISIER As String = "FISIERUL DE INTRARE"
Public Const S_EXPORT As String = "EXPORT"
Public Const S_TICHETE As String = "TICHETE (SERVICENOW)"
Public Const S_ALTELE As String = "ALTELE"

Private mValori As Object       ' cheie -> valoare efectiva pentru sistemul activ
Private mRanduri As Object      ' cheie -> randul din Config
Private mProfil As String       ' sistemul activ
Private mProfilGol As Boolean   ' SistemActiv gol in Config (v3.46): mProfil = primul sistem, pana alege formularul
Private mColActiv As Long       ' coloana sistemului activ (0 = nu exista)
Private mValid As Boolean

' =====================================================================
'  Citire valori (pentru sistemul activ)
' =====================================================================
Public Function Cfg(ByVal cheie As String) As String
    AsiguraCache
    If Not mValori.Exists(cheie) Then
        Err.Raise ERR_CONFIG, "Setari", "Lipseste cheia '" & cheie & "' din foaia Config."
    End If
    Cfg = mValori(cheie)
End Function

' Ca Cfg, dar fara eroare: daca lipseste sau este goala, intoarce valoarea implicita.
Public Function CfgOptional(ByVal cheie As String, ByVal implicit As String) As String
    AsiguraCache
    CfgOptional = implicit
    If mValori.Exists(cheie) Then
        If Len(mValori(cheie)) > 0 Then CfgOptional = mValori(cheie)
    End If
End Function

Public Function CfgNum(ByVal cheie As String) As Long
    Dim s As String

    s = Cfg(cheie)
    If Not IsNumeric(s) Then
        Err.Raise ERR_CONFIG, "Setari", "Cheia '" & cheie & "' trebuie sa fie numar, dar este '" & s & "'."
    End If
    CfgNum = CLng(CDbl(s))
End Function

Public Function CfgBool(ByVal cheie As String) As Boolean
    Dim s As String

    s = UCase$(Cfg(cheie))
    Select Case s
        Case "DA"
            CfgBool = True
        Case "NU"
            CfgBool = False
        Case Else
            Err.Raise ERR_CONFIG, "Setari", "Cheia '" & cheie & "' trebuie sa fie DA sau NU, dar este '" & s & "'."
    End Select
End Function

Public Function CfgBoolOptional(ByVal cheie As String, ByVal implicit As Boolean) As Boolean
    Select Case UCase$(CfgOptional(cheie, IIf(implicit, "DA", "NU")))
        Case "DA": CfgBoolOptional = True
        Case "NU": CfgBoolOptional = False
        Case Else: CfgBoolOptional = implicit
    End Select
End Function

' ---------------------------------------------------------------------
'  Scriere. Valoarea ajunge acolo de unde se citeste acum: in coloana
'  sistemului activ daca acolo exista deja o valoare, altfel in Comun.
' ---------------------------------------------------------------------
Public Sub CfgSet(ByVal cheie As String, ByVal valoare As String, Optional ByVal explicatie As String = "")
    Dim ws As Worksheet
    Dim r As Long, c As Long
    Dim evenimente As Boolean

    AsiguraCache
    Set ws = FoaieConfig()

    evenimente = Application.EnableEvents
    Application.EnableEvents = False
    If mRanduri.Exists(cheie) Then
        r = mRanduri(cheie)
        c = COL_COMUN
        If mColActiv > 0 Then
            If Len(Trim$(CStr(ws.Cells(r, mColActiv).Value))) > 0 Then c = mColActiv
        End If
        ws.Cells(r, c).Value = valoare
    Else
        r = PozitieInSectiune(ws, S_ALTELE, ColoanaExplicatie(ws))
        ws.Rows(r).Insert
        ws.Cells(r, COL_CHEIE).Value = cheie
        ws.Cells(r, COL_COMUN).Value = valoare
        ws.Cells(r, ColoanaExplicatie(ws)).Value = explicatie
    End If
    Application.EnableEvents = evenimente

    If StrComp(cheie, "SistemActiv", vbTextCompare) = 0 Or Not mRanduri.Exists(cheie) Then
        mValid = False
    Else
        mValori(cheie) = Trim$(valoare)
    End If
End Sub

' Scrie valoarea in coloana unui sistem anume (de ex. dupa "Invata sistem nou").
' Fara coloana pentru el, scrie in Comun.
' Valoarea unei chei pentru un sistem anume, oricare e sistemul activ: coloana lui, altfel Comun, altfel implicit
' (v3.53: DosarSpares / DosarShareSpares sunt ale lui EP1, iar binder-ul se poate face inainte de trecerea pe EP1).
Public Function CfgPentruProfil(ByVal cheie As String, ByVal profil As String, ByVal implicit As String) As String
    Dim ws As Worksheet
    Dim r As Long, c As Long
    Dim v As String

    CfgPentruProfil = implicit
    AsiguraCache
    If Not mRanduri.Exists(cheie) Then Exit Function
    Set ws = FoaieConfig()
    r = mRanduri(cheie)
    c = ColoanaProfil(ws, profil)
    If c > 0 Then v = Trim$(CStr(ws.Cells(r, c).Value))
    If Len(v) = 0 Then v = Trim$(CStr(ws.Cells(r, COL_COMUN).Value))
    If Len(v) > 0 Then CfgPentruProfil = v
End Function

Public Sub CfgSetPentruProfil(ByVal cheie As String, ByVal profil As String, ByVal valoare As String)
    Dim ws As Worksheet
    Dim r As Long, c As Long
    Dim evenimente As Boolean

    AsiguraCache
    If Not mRanduri.Exists(cheie) Then
        CfgSet cheie, valoare
        Exit Sub
    End If
    Set ws = FoaieConfig()
    r = mRanduri(cheie)
    c = ColoanaProfil(ws, profil)
    If c = 0 Then c = COL_COMUN
    evenimente = Application.EnableEvents
    Application.EnableEvents = False
    ws.Cells(r, c).Value = valoare
    Application.EnableEvents = evenimente
    mValid = False
End Sub

Public Sub InvalideazaCache()
    mValid = False
End Sub

' =====================================================================
'  Sisteme (profiluri)
' =====================================================================
Public Function ProfilActiv() As String
    AsiguraCache
    ProfilActiv = mProfil
End Function

' True = SistemActiv e gol in Config (nu se stie inca formularul); ProfilActiv() da atunci primul sistem.
Public Function ProfilGol() As Boolean
    AsiguraCache
    ProfilGol = mProfilGol
End Function

Public Function ProfilActivSigur() As String
    On Error Resume Next
    ProfilActivSigur = ProfilActiv()
End Function

' Numele sistemelor = capetele de coloana dintre Comun si Explicatie.
Public Function Profile() As Collection
    Dim ws As Worksheet
    Dim c As Long, cExp As Long
    Dim lista As New Collection
    Dim nume As String

    Set ws = FoaieConfig()
    cExp = ColoanaExplicatie(ws)
    For c = COL_COMUN + 1 To cExp - 1
        nume = Trim$(CStr(ws.Cells(RAND_CAP_CONFIG, c).Value))
        If Len(nume) > 0 Then lista.Add nume
    Next c
    Set Profile = lista
End Function

' Valoarea unei chei pentru un sistem oarecare (nu doar cel activ):
' coloana sistemului daca e completata, altfel Comun.
Public Function ValoarePentruProfil(ByVal cheie As String, ByVal profil As String) As String
    Dim ws As Worksheet
    Dim r As Long, c As Long

    AsiguraCache
    If Not mRanduri.Exists(cheie) Then Exit Function
    Set ws = FoaieConfig()
    r = mRanduri(cheie)
    ValoarePentruProfil = Trim$(CStr(ws.Cells(r, COL_COMUN).Value))
    c = ColoanaProfil(ws, profil)
    If c > 0 Then
        If Len(Trim$(CStr(ws.Cells(r, c).Value))) > 0 Then ValoarePentruProfil = Trim$(CStr(ws.Cells(r, c).Value))
    End If
End Function

Public Function NumeFoaiePasi(ByVal profil As String) As String
    NumeFoaiePasi = PREFIX_PASI & profil
End Function

Public Function FoaiePasiActiva() As Worksheet
    Dim ws As Worksheet
    Dim nume As String

    nume = NumeFoaiePasi(ProfilActiv())
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nume)
    On Error GoTo 0
    If ws Is Nothing Then
        Err.Raise ERR_CONFIG, "Setari", "Lipseste foaia de pasi '" & nume & "' pentru sistemul activ. " & _
                  "Apasa ""Pregateste foile"" in Panou."
    End If
    Set FoaiePasiActiva = ws
End Function

' Verifica inainte de rulare ca sistemul activ are tot ce ii trebuie.
Public Sub VerificaProfil()
    AsiguraCache
    If Len(mProfil) = 0 Then
        Err.Raise ERR_CONFIG, "Setari", "Nu este ales niciun sistem. Alege S4, PT ... in Panou."
    End If
    If mColActiv = 0 Then
        Err.Raise ERR_CONFIG, "Setari", "Sistemul '" & mProfil & "' nu are coloana in foaia Config."
    End If
    FoaiePasiActiva
End Sub

' "" daca numele este bun pentru un sistem nou, altfel motivul.
Public Function NumeProfilInvalid(ByVal nume As String) As String
    Dim i As Long
    Dim p As Variant

    If Len(nume) = 0 Or Len(nume) > 20 Then
        NumeProfilInvalid = "Numele trebuie sa aiba intre 1 si 20 de caractere."
        Exit Function
    End If
    For i = 1 To Len(nume)
        If Not (Mid$(nume, i, 1) Like "[A-Za-z0-9_]") Then
            NumeProfilInvalid = "Numele poate avea doar litere, cifre si _ (fara spatii sau diacritice)."
            Exit Function
        End If
    Next i
    Select Case UCase$(nume)
        Case "COMUN", "CHEIE", "EXPLICATIE"
            NumeProfilInvalid = "Numele '" & nume & "' este rezervat."
            Exit Function
    End Select
    For Each p In Profile()
        If StrComp(CStr(p), nume, vbTextCompare) = 0 Then
            NumeProfilInvalid = "Exista deja sistemul '" & nume & "'."
            Exit Function
        End If
    Next p
    If FoaieExista(NumeFoaiePasi(nume)) Then
        NumeProfilInvalid = "Exista deja foaia '" & NumeFoaiePasi(nume) & "'."
    End If
End Function

' Adauga coloana unui sistem nou in Config, copiind valorile sistemului "sursa".
Public Sub ProfilNou(ByVal nume As String, ByVal sursa As String)
    Dim ws As Worksheet
    Dim cExp As Long, cSursa As Long, ultim As Long

    Set ws = FoaieConfig()
    cExp = ColoanaExplicatie(ws)
    cSursa = ColoanaProfil(ws, sursa)
    ultim = ws.Cells(ws.Rows.Count, COL_CHEIE).End(xlUp).Row

    Application.EnableEvents = False
    ws.Columns(cExp).Insert                       ' Explicatie se muta la dreapta
    ws.Cells(RAND_CAP_CONFIG, cExp).Value = nume
    If cSursa > 0 And ultim > RAND_CAP_CONFIG Then
        ws.Range(ws.Cells(RAND_CAP_CONFIG + 1, cExp), ws.Cells(ultim, cExp)).Value = _
            ws.Range(ws.Cells(RAND_CAP_CONFIG + 1, cSursa), ws.Cells(ultim, cSursa)).Value
    End If
    Application.EnableEvents = True

    Foi.FormateazaConfig ws
    InvalideazaCache
End Sub

Public Function ColoanaExplicatie(ByVal ws As Worksheet) As Long
    Dim c As Long, ultim As Long

    ultim = ws.Cells(RAND_CAP_CONFIG, ws.Columns.Count).End(xlToLeft).Column
    For c = COL_COMUN + 1 To ultim
        If StrComp(Trim$(CStr(ws.Cells(RAND_CAP_CONFIG, c).Value)), "Explicatie", vbTextCompare) = 0 Then
            ColoanaExplicatie = c
            Exit Function
        End If
    Next c
    Err.Raise ERR_CONFIG, "Setari", "Foaia Config nu are coloana Explicatie pe randul " & RAND_CAP_CONFIG & ". " & _
              "Apasa ""Pregateste foile"" in Panou."
End Function

Public Function ColoanaProfil(ByVal ws As Worksheet, ByVal profil As String) As Long
    Dim c As Long, cExp As Long

    If Len(profil) = 0 Then Exit Function
    cExp = ColoanaExplicatie(ws)
    For c = COL_COMUN + 1 To cExp - 1
        If StrComp(Trim$(CStr(ws.Cells(RAND_CAP_CONFIG, c).Value)), profil, vbTextCompare) = 0 Then
            ColoanaProfil = c
            Exit Function
        End If
    Next c
End Function

' =====================================================================
'  Catalogul cheilor: sectiune, cheie, valoare implicita (Comun), tip,
'  explicatie. Tip: TEXT, NUM, DANU, LISTA:a,b
' =====================================================================
Public Function Catalog() As Collection
    Dim l As New Collection

    K l, S_SISTEM, "SistemActiv", "", "TEXT", "Sistemul pe care ruleaza robotul. Il alege fisierul de intrare (formularul invatat), sau Panou. Pentru fiecare sistem exista o coloana aici si o foaie Pasi_<nume>."
    K l, S_SISTEM, "SapTitluContine", "", "TEXT", "Fragment din titlul ferestrei SAP care arata sistemul (de ex. SID-ul, PHL). Gol = orice fereastra SAP. Completeaza-l pe fiecare sistem daca ai deschise in acelasi timp S4 si PT."
    K l, S_SISTEM, "DeschideSapAutomat", "DA", "DANU", "DA = la pornire, daca SAP nu e deschis pentru sistemul rularii (nicio fereastra cu SapTitluContine in titlu), robotul il deschide din SAP Logon lasat deschis pe ecran: Ctrl+F, SapLogonCauta (gol = SapTitluContine, de ex. PPT sau PHL), ENTER; apoi asteapta logarea (TimeoutLogonSec) si continua cu pasul 1. NU = SAP trebuie sa fie deja deschis."
    K l, S_SISTEM, "SapLogonCale", "", "TEXT", "Unde e saplogon.exe, daca SAP Logon trebuie pornit de robot. Gol = locurile obisnuite (Program Files\SAP\FrontEnd\SAPgui)."
    K l, S_SISTEM, "SapLogonCauta", "", "TEXT", "Ce scrie robotul in cautarea din SAP Logon (dupa Ctrl+F) ca sa deschida sistemul. Gol = SapTitluContine (de ex. PPT, PHL). Scrie numele conexiunii daca SID-ul gaseste mai multe intrari."

    K l, S_FERESTRE, "SapClase", "SAP_FRONTEND_SESSION", "TEXT", "Clasa ferestrei principale SAP. O vezi cu Diagnostic ferestre (Panou), coloana Clasa din Log. Mai multe variante se despart prin |"
    K l, S_FERESTRE, "PopupClase", "#32770", "TEXT", "Clasa popup-urilor SAP (Save As, Export as, Find Variant). O vezi tot cu Diagnostic ferestre. Mai multe variante se despart prin |"
    K l, S_FERESTRE, "WebClase", "Chrome_WidgetWin_1", "TEXT", "Clasa ferestrei browserului pentru pasii cu Fereastra WEB (de ex. tichetele): Chrome_WidgetWin_1 = Edge si Chrome. Mai multe variante se despart prin |"
    K l, S_FERESTRE, "WebTitluContine", "CSM/FSM|ServiceNow", "TEXT", "Paginile din browser (Edge, Chrome) pe care Invata sistem nou le noteaza ca pe SAP (click-uri, taste, poze), de ex. tichetele: fragment din titlul ferestrei, variante despartite prin |. Gol = nicio pagina din browser."
    K l, S_FERESTRE, "SapSaltAutomat", "DA", "DANU", "DA = in SAP GUI e pornit saltul automat in campul urmator cand valoarea umple campul (Automatic TAB, ca de obicei): tasta URMATORUL din pasi apasa TAB doar cand SAP nu a sarit (lista de istoric deschisa). NU = saltul automat e oprit in SAP GUI: URMATORUL apasa mereu TAB."

    K l, S_TIMPI, "TimeoutSec", "10", "NUM", "Cate secunde astept un ecran inainte sa opresc robotul. Un pas poate avea timeout propriu (coloana Timeout sec din Pasi)."
    K l, S_TIMPI, "TimeoutExportSec", "30", "NUM", "Cate secunde astept ca Excelul sa deschida exportul facut de SAP."
    K l, S_TIMPI, "TimeoutLogonSec", "90", "NUM", "Cat asteapta robotul fereastra SAP dupa ce a deschis sistemul din SAP Logon (logarea). Daca SAP cere ceva la logare (de ex. alta sesiune deschisa), il rezolvi tu in timpul asta."
    K l, S_TIMPI, "DebugPauzaSec", "5", "NUM", "Butonul ""Pasi la 5 s"" (debugging): robotul face toti pasii, dar asteapta atatea secunde inainte de fiecare; numaratoarea inversa se vede chiar pe buton. Click pe buton cat ruleaza = pauza / continua."
    K l, S_TIMPI, "TimeoutPopupOptionalSec", "5", "NUM", "Cat asteapta un pas TASTE_DACA_APARE fereastra lui (cand pasul nu are Timeout sec propriu). Daca nu apare, robotul sare peste pas."
    K l, S_TIMPI, "PauzaTasteMs", "10", "NUM", "Pauza intre doua taste, in milisecunde (pe langa 15 ms pe tasta, fixe in cod). Cu RitmSap = DA conteaza doar dupa tastele care pot trimite ecranul la server (ENTER, F-uri, sageti) si la ritmul simplu."
    K l, S_TIMPI, "RitmSap", "DA", "DANU", "DA (v3.98) = dupa fiecare TAB, CTRL+TAB sau text tastat in SAP robotul asteapta ca SAP sa termine (procesorul SAP linistit, fereastra din fata stabila), nu o pauza fixa: repede pe priza, cat ii trebuie SAP-ului pe baterie. NU = ca pana la v3.97 (PauzaTasteMs intre taste)."
    K l, S_TIMPI, "LinisteTastaMs", "30", "NUM", "Ritm SAP: cate ms sta SAP linistit dupa o tasta, inainte de urmatoarea. Mareste (de ex. 60) daca SAP tot pierde campuri. Dupa o reluare ceruta de VERIFICA robotul o tripleaza singur pana la tichetul urmator."
    K l, S_TIMPI, "AsteptareTastaMaxMs", "3000", "NUM", "Ritm SAP: cel mult atatea ms asteapta robotul dupa o tasta cand SAP e foarte lent; apoi merge mai departe si scrie in Log."
    K l, S_TIMPI, "PauzaPasMs", "1000", "NUM", "Cel mult atat asteapta robotul dupa ce apare un ecran, inainte de prima tasta (ms). Mai putin doar cand vede ca SAP e liber (vezi LinisteEcranMs)."
    K l, S_TIMPI, "LinisteEcranMs", "300", "NUM", "Daca ecranul nou sta nemiscat atatea ms, robotul nu mai asteapta tot PauzaPasMs: pe ecranul SAP doar cu mouse-ul deasupra si fara clepsidra, la popup-uri oricum. 0 = mereu PauzaPasMs."
    K l, S_TIMPI, "LinisteEcranLocalMs", "100", "NUM", "Ritm SAP (v4.00): dupa taste care raman in ecran (TAB, text), inainte de pasul urmator ajunge ca ecranul sa stea nemiscat atatea ms, cu procesorul SAP linistit (in loc de LinisteEcranMs). 0 = LinisteEcranMs si aici."
    K l, S_TIMPI, "AsteptareInteligenta", "DA", "DANU", "DA = pasii ASTEAPTA_SCHIMBARE asteapta cat lucreaza SAP. NU = devin pauzele fixe vechi (a doua valoare din liniste|rezerva). Comutatorul de rezerva daca ceva nu merge."
    K l, S_TIMPI, "ServerContoare", "MASOARA", "LISTA:MASOARA,DA,NU", "Server SAP (v4.03): dupa ENTER si F-uri robotul citeste contoarele I/O ale SAP Logon (reteaua), ca sa vada cand a raspuns serverul. MASOARA = doar un rand in Log la pasul urmator. DA = in plus, cu mouse-ul in alta parte, ecranul nou e gata cand serverul a raspuns si SAP e linistit, fara toata PauzaPasMs (niciodata la pasii care creeaza documente). NU = nimic."
    K l, S_TIMPI, "EnergieRulare", "DA", "DANU", "DA (v4.01) = cat ruleaza robotul (si toata lista de tichete): ceasul Windows la 1 ms (asteptarile scurte chiar scurte), Excel si SAP scoase din economisirea de energie a Windows (pe baterie) si fara sleep sau stingerea ecranului. La sfarsit totul revine. NU = ca pana la v4.00."
    K l, S_TIMPI, "TextPrinTaste", "DA", "DANU", "DA = pasii TEXT tasteaza textul litera cu litera, fara clipboard; tranzactiile din caseta de comanda (dupa CTRL+/) merg tot cu Ctrl+V. NU = toate textele cu Ctrl+V."

    K l, S_RULARE, "ModProcesare", "TICHETE", "LISTA:TICHETE,FISIERE", "TICHETE = robotul ia formularul din primul tichet (blocurile cu pasi WEB sau ASTEAPTA_FISIER, de ex. Tichet), apoi face SAP. FISIERE = sare peste blocurile de tichete si porneste cu SAP pe fisierul de intrare (Downloads sau ales). Se schimba din Panou (Process tickets mode / Process files mode)."
    K l, S_RULARE, "DryRun", "DA", "DANU", "DA = Test: robotul se opreste inaintea primului pas care creeaza documente. Se schimba din Panou."
    K l, S_RULARE, "ConfirmaFactura", "NU", "DANU", "DA = cere confirmare inainte de pasul care creeaza facturi. Doar aici, in Config (din v3.46 nu mai e in Panou)."
    K l, S_RULARE, "RuleazaPanaLaPasul", "0", "NUM", "0 = toti pasii. Altfel robotul se opreste dupa pasul cu acest Nr. Se schimba din Panou."
    K l, S_RULARE, "BlocuriSarite", "", "TEXT", "Blocurile de pasi care NU ruleaza, despartite prin ; (coloana Bloc din Pasi). Se bifeaza din Panou."
    K l, S_RULARE, "ModConcentrare", "NU", "DANU", "DA = cat esti pe Panou, ribbon-ul se strange si bara de formule se ascunde. Se schimba din Panou."

    K l, S_FISIER, "SursaFisier", "AUTO", "LISTA:AUTO,MANUAL", "AUTO = cel mai nou fisier din Downloads. MANUAL = fisierul din CaleFisier. Se schimba din Panou."
    K l, S_FISIER, "CaleFisier", "", "TEXT", "Fisierul de intrare pentru /RB4R/SD_SO_CR. In modul AUTO se completeaza singur la fiecare rulare."
    K l, S_FISIER, "DosarDownloads", "", "TEXT", "Gol = dosarul Downloads al utilizatorului. Altfel, dosarul din care se ia ultimul fisier."
    K l, S_FISIER, "FiltruDownloads", "xlsx;xls;xlsm;csv", "TEXT", "Extensiile acceptate in modul AUTO, despartite prin ;"
    K l, S_FISIER, "IgnoraDownloads", "_ORDERS_;_INVOICES_", "TEXT", "Fisierele al caror nume contine aceste fragmente sunt sarite in modul AUTO (exporturile robotului)."
    K l, S_FISIER, "RecunoasteFormulare", "DA", "DANU", "DA = robotul recunoaste formularele invatate (foaia Sabloane, de ex. PPT Manual) si trece singur pe sistemul lor; un fisier care seamana, dar difera, e oprit cu avertisment. NU = ignora formularele."

    K l, S_EXPORT, "DosarExport", "", "TEXT", "Unde se salveaza exporturile. Gol = acelasi dosar ca fisierul de intrare."

    K l, S_TICHETE, "ServiceNowUrl", "", "TEXT", "Link-ul listei tale de tichete din ServiceNow (Process tickets mode): robotul o deschide in Edge-ul lui, iar din adresa serverului citeste si inchide tichetele prin API. Merge si doar adresa serverului."
    K l, S_TICHETE, "TichetTabel", "x_demo_case", "TEXT", "Tabelul tichetelor in ServiceNow (din adresa unui tichet: .../record/<tabel>/<id>)."
    K l, S_TICHETE, "EdgeDriverCale", "C:\WebDriver\msedgedriver.exe", "TEXT", "Unde e msedgedriver.exe. Versiunea lui trebuie sa fie exact a lui Edge (edge://version)."
    K l, S_TICHETE, "EdgeProfil", "%LOCALAPPDATA%\RobotSAP\EdgeProfil", "TEXT", "Profilul Edge al robotului (separat de al tau: pe al tau Edge nu deschide portul de depanare)."
    K l, S_TICHETE, "EdgePort", "9222", "NUM", "Portul de depanare al Edge-ului robotului."
    K l, S_TICHETE, "DriverPort", "9515", "NUM", "Portul pe care asculta msedgedriver."
    K l, S_TICHETE, "TichetAles", "", "TEXT", "Gol = selectia Primul Open. Altfel, un numar de tichet sau o lista. Se schimba din Panou (Tichet: Ales)."
    K l, S_TICHETE, "TicheteToateOpen", "NU", "DANU", "In selectia Primul Open: DA = toate tichetele Open ale tale, de la cel mai vechi. Se schimba din Panou."
    K l, S_TICHETE, "PauzaIntreTicheteSec", "1", "NUM", "Liste de tichete (v4.01): cate secunde asteapta robotul intre doua tichete. Cat dureaza pauza, OPRESTE opreste lista curat, intre tichete. 0 = fara pauza; cel mult 60. Pana la v4.00 erau 5 s fixe."
    K l, S_TICHETE, "NotificareMail", "DA", "DANU", "DA (v4.01) = cand o lista de tichete se termina sau se opreste si cand SENTRY MODE pune pauza, robotul iti trimite un mail din Outlook (catre tine) si face Excel sa clipeasca in bara de jos, fara sa-i dea focusul. NU = doar clipeste. Proba: meniul Unelte > Mail de proba."
    K l, S_TICHETE, "NotificareMailCatre", "", "TEXT", "Unde merge mailul de notificare (v4.01). Gol = adresa ta din Outlook."
    K l, S_TICHETE, "SentryListe", "", "TEXT", "SENTRY MODE (v3.80, doar citire): link-urile listelor tale din ServiceNow Workspace, despartite prin spatiu sau rand nou. Robotul le citeste la 2 minute. Gol = lista din ServiceNowUrl."
    K l, S_TICHETE, "TichetInchideTaburi", "DA", "DANU", "DA (v3.82) = inainte de fiecare tichet robotul inchide taburile de tichete din Workspace (Edge-ul robotului), ca sa nu treaca de limita ServiceNow. Un tab care cere confirmare ramane deschis. NU = le lasa."
    K l, S_TICHETE, "UnblockComentariu", "{COMANDA} please unblock order / contact responsible person to unblock order, thank you!", "TEXT", "PT (v4.09): comanda blocata de Approval Framework (VF01: No billing documents were generated). Robotul scrie la tichet Sales Order Numbers = comanda, acest comentariu (vazut de client; {COMANDA} = numarul comenzii) si apasa Mark as Awaiting Info (v4.10; in v4.09 Request Info), apoi trece la tichetul urmator."
    K l, S_TICHETE, "SentryListeOprite", "", "TEXT", "SENTRY MODE (v3.81): numerele listelor din SentryListe pe care nu le urmaresti acum (de ex. 2). Gol = toate. Se schimba din Panou: butonul SENTRY MODE."
    K l, S_TICHETE, "SentryInactivMin", "2", "NUM", "SENTRY MODE (v3.81, Real): incepe un tichet doar dupa atatea minute fara mouse si tastatura (ca sa nu lucreze peste tine)."
    K l, S_TICHETE, "SentryAnuntSec", "15", "NUM", "SENTRY MODE (v3.81, Real): cate secunde sta anuntul dinaintea fiecarui tichet (Da = acum, Nu = amana 10 minute, niciun clic = incepe)."
    K l, S_TICHETE, "SentryPregatite", "4", "NUM", "SENTRY MODE (v4.04): cate tichete din capul cozii pregateste Sentry din timp, doar citire (starea si numerele din ServiceNow, formularul in Downloads\RobotSAP-pregatite, recunoasterea lui, OCR-ul PDF-urilor scanate in fundal, credit note si aprobarea EP1), cand robotul sta si nu ai atins mouse-ul sau tastatura de 20 s. Robotul ia apoi formularul de acolo. Un tichet cu problema: in Log, in meniul SENTRY si pe mail (NotificareMail); in Real nu il ia. 0 = deloc; cel mult 4."
    K l, S_TICHETE, "Dosar3rdPartyHCGB", "", "TEXT", "Doar EP1 (coloana EP1): unde se fac dosarele tichetelor 3rd Party HCGB (Spares / Chargeable: <numar> <titlu>, cu Binder1.pdf). Gol = Downloads\3rdPartyHCGB. Din Panou: meniul ... > Dosar 3rdPartyHCGB."
    K l, S_TICHETE, "DosarShare3rdPartyHCGB", "", "TEXT", "Doar EP1 (coloana EP1): dosarul se copiaza dupa inchidere in <an>\<LL. Luna>. Pentru Intercompany 0% TVA, robotul foloseste folderul 30_FACTURI+REQUESTS de langa 80_3rd Party invoices. Gol = nu se copiaza. Din Panou: meniul ... > Dosar share 3rdPartyHCGB."
    K l, S_TICHETE, "MailFacturaMin", "10", "NUM", "EP1 (Spares / Chargeable): cate minute astept in Outlook mailul cu PDF-ul facturii (dupa F.61)."
    K l, S_TICHETE, "FacturaMailInFundal", "NU", "DANU", "Liste de tichete EP1 (v4.05): DA = daca dupa F.61 mailul cu factura nu e inca in Inbox, robotul nu il asteapta: trece la tichetul urmator (F-22 etc.) si termina tichetul (factura din mail, binder, atasare, inchidere, share) cand vine mailul, intre tichete sau la sfarsitul listei, in limita MailFacturaMin de la F.61. Doar tichetele cu un singur formular (nu Intercompany cu mai multe), doar cand mai urmeaza un tichet. NU = asteapta mailul ca pana acum."
    K l, S_TICHETE, "BinderSpares", "DA", "DANU", "DA = la tichetele EP1 (Spares / Chargeable) robotul face binder-ul (cere Python cu pypdf si extract-msg). NU = sare peste binder."
    K l, S_TICHETE, "InstalareAutomata", "DA", "DANU", "DA (v3.92) = la prima pornire robotul verifica Python (pypdf, Pillow, extract-msg) si Tesseract OCR si instaleaza ce lipseste, fara ferestre si fara administrator (pip --user; Tesseract in LOCALAPPDATA). v3.93: in fundal (doar OCR-ul si binder-ul il asteapta); gata o data = LOCALAPPDATA\RobotSAP\dependinte.ok si nu mai verifica. O problema doar se scrie in Log. NU = nu verifica si nu instaleaza nimic."
    K l, S_TICHETE, "CodTvaIntercompany", "A4", "TEXT", "Doar EP1 (coloana EP1, v3.85): codul de TVA din F-22 (Item 2) la formularele Intercompany_EP1 (HC Central Charge, fara TVA)."
    K l, S_TICHETE, "BusinessAreaIntercompany", "1090", "TEXT", "Doar EP1 (coloana EP1, v3.85): Business Area din F-22 (Item 2) la Intercompany_EP1, scris doar cand formularul are Cost Centre (C21), impreuna cu Cost Center."
    K l, S_TICHETE, "AprobareInternalUser", "", "TEXT", "Doar EP1 (coloana EP1, v3.78): tichetele cu unul din aceste Internal User in ServiceNow cer aprobarea (Initiate Approval) inainte de SAP: aprobat = merge in SAP; netrimis = Initiate Approval si tichetul se sare; in asteptare = se sare. Mai multe nume (v3.83): despartite cu ; (de ex. Nume Unu; Nume Doi). La importul setarilor, numele vechi se unesc cu cele noi. Gol = fara aprobare."
    K l, S_TICHETE, "AprobareApprover", "", "TEXT", "Doar EP1 (v3.78): user ID-ul aprobatorului ales in Approvers la Initiate Approval (cel din lista, User ID: ...)."
    K l, S_TICHETE, "AprobareComentariu", "", "TEXT", "Doar EP1 (v3.78): textul din Comments la Initiate Approval; {CLIENT} = Customer Number din formular."
    K l, S_TICHETE, "ConfirmaAprobare", "DA", "DANU", "DA = in Real, inainte de Request Approval robotul iti arata ce a completat (aprobator, comentariu, fisiere) si cere Da/Nu. NU = trimite fara intrebare."
    K l, S_TICHETE, "ConfirmaTichet", "NU", "DANU", "DA = in modul Real cere confirmare inainte sa inchida tichetul (Resolved, cu facturile)."

    K l, S_ALTELE, "CapturiInregistrare", "DA", "DANU", "DA = la Invata sistem nou se salveaza capturi de ecran ale ferestrei SAP (la taste, ferestre noi si cand termina SAP) in Downloads\Robot SAP inregistrari, plus o arhiva .zip pe care o poti trimite pentru interpretare. NU = fara capturi."
    K l, S_ALTELE, "CutieNeagra", "10", "NUM", "Cutia neagra (v4.02): dupa fiecare pas robotul tine in memorie ecranul din fata (SAP), doar ultimele atatea (cel mult 30; 0 = oprita). La o oprire le pune, cu Log-ul tichetului, intr-un zip in Downloads\Robot SAP cutie neagra, gata de trimis in conversatie. Nu scrie nimic pe disc pana la oprire."

    Set Catalog = l
End Function

Private Sub K(ByVal l As Collection, ByVal sectiune As String, ByVal cheie As String, _
              ByVal implicit As String, ByVal tip As String, ByVal explicatie As String)
    l.Add Array(sectiune, cheie, implicit, tip, explicatie)
End Sub

Public Function DescriereSectiune(ByVal sectiune As String) As String
    Select Case sectiune
        Case S_SISTEM: DescriereSectiune = "Ce sistem SAP folosesti si cum il recunoaste robotul."
        Case S_FERESTRE: DescriereSectiune = "Cum recunoaste robotul ferestrele SAP. Se schimba rar."
        Case S_TIMPI: DescriereSectiune = "Cat asteapta robotul. Mareste valorile daca sistemul este lent."
        Case S_RULARE: DescriereSectiune = "Cum ruleaza robotul. Toate se pot schimba si din Panou."
        Case S_FISIER: DescriereSectiune = "De unde ia robotul fisierul de intrare."
        Case S_EXPORT: DescriereSectiune = "Unde ajung fisierele exportate din SAP."
        Case S_TICHETE: DescriereSectiune = "Tichetele ServiceNow (Process tickets mode): Edge-ul robotului si msedgedriver."
        Case S_ALTELE: DescriereSectiune = "Alte setari (v3.79: cheile nefolosite PasCuPas si MarimeCalup au fost scoase)."
    End Select
End Function

' cheie -> tip (pentru validarile din foaia Config)
Public Function Tipuri() As Object
    Dim d As Object
    Dim it As Variant

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For Each it In Catalog()
        d(it(1)) = it(3)
    Next it
    Set Tipuri = d
End Function

Public Function TitluSectiune(ByVal sectiune As String) As String
    TitluSectiune = ChrW$(9632) & "  " & sectiune
End Function

Public Function EsteRandSectiune(ByVal text As String) As Boolean
    EsteRandSectiune = (Left$(text, 1) = ChrW$(9632))
End Function

' =====================================================================
'  Pregatire / migrare foaie Config. Idempotent.
'  Intoarce True daca a schimbat structura foii.
' =====================================================================
Public Function AsiguraConfig() As Boolean
    Dim ws As Worksheet
    Dim schimbat As Boolean

    Set ws = Foi.FoaieSauNoua(FOAIE_CONFIG, 2)

    If StrComp(CStr(ws.Cells(1, 1).Value), "Cheie", vbTextCompare) = 0 And _
       StrComp(CStr(ws.Cells(1, 2).Value), "Valoare", vbTextCompare) = 0 Then
        ' formatul vechi (v2): Cheie | Valoare | Explicatie pe randul 1
        ScrieConfigNou ws, CitesteConfigV2(ws)
        schimbat = True
    ElseIf StrComp(CStr(ws.Cells(RAND_CAP_CONFIG, COL_CHEIE).Value), "Cheie", vbTextCompare) <> 0 Then
        If Application.WorksheetFunction.CountA(ws.Cells) > 0 Then
            Err.Raise ERR_CONFIG, "Setari", "Foaia Config are un format necunoscut " & _
                      "(capul de tabel Cheie | Comun | ... trebuie sa fie pe randul " & RAND_CAP_CONFIG & ")."
        End If
        ScrieConfigNou ws, CreateObject("Scripting.Dictionary")
        schimbat = True
    Else
        schimbat = AdaugaCheiLipsa(ws)
    End If

    If schimbat Then Foi.FormateazaConfig ws
    InvalideazaCache
    AsiguraConfig = schimbat
End Function

' Compatibilitate cu butoanele / macro-urile vechi.
Public Sub PregatesteFisier()
    Foi.PregatesteToate
End Sub

Public Sub AsiguraChei()
    AsiguraConfig
End Sub

' =====================================================================
'  Interne
' =====================================================================
Private Sub AsiguraCache()
    Dim ws As Worksheet
    Dim v As Variant
    Dim r As Long, ultim As Long, cExp As Long
    Dim k As String, valoare As String

    If mValid Then Exit Sub

    If mValori Is Nothing Then
        Set mValori = CreateObject("Scripting.Dictionary")
        mValori.CompareMode = vbTextCompare
        Set mRanduri = CreateObject("Scripting.Dictionary")
        mRanduri.CompareMode = vbTextCompare
    Else
        mValori.RemoveAll
        mRanduri.RemoveAll
    End If
    mProfil = ""
    mProfilGol = False
    mColActiv = 0

    Set ws = FoaieConfig()
    cExp = ColoanaExplicatie(ws)
    ultim = ws.Cells(ws.Rows.Count, COL_CHEIE).End(xlUp).Row

    If ultim > RAND_CAP_CONFIG Then
        v = ws.Range(ws.Cells(RAND_CAP_CONFIG + 1, 1), ws.Cells(ultim, cExp)).Value

        For r = 1 To UBound(v, 1)
            If StrComp(Trim$(CStr(v(r, COL_CHEIE))), "SistemActiv", vbTextCompare) = 0 Then
                mProfil = Trim$(CStr(v(r, COL_COMUN)))
                Exit For
            End If
        Next r
        If Len(mProfil) = 0 Then                    ' gol pana alege formularul: lucrez cu primul sistem
            If cExp - 1 > COL_COMUN Then mProfil = Trim$(CStr(ws.Cells(RAND_CAP_CONFIG, COL_COMUN + 1).Value))
            mProfilGol = (Len(mProfil) > 0)
        End If
        mColActiv = ColoanaProfil(ws, mProfil)

        For r = 1 To UBound(v, 1)
            k = Trim$(CStr(v(r, COL_CHEIE)))
            If EsteCheie(k) Then
                If Not mValori.Exists(k) Then
                    valoare = Trim$(CStr(v(r, COL_COMUN)))
                    If mColActiv > 0 Then
                        If Len(Trim$(CStr(v(r, mColActiv)))) > 0 Then valoare = Trim$(CStr(v(r, mColActiv)))
                    End If
                    mValori.Add k, valoare
                    mRanduri.Add k, r + RAND_CAP_CONFIG
                End If
            End If
        Next r
    End If
    mValid = True
End Sub

' Cheile reale nu au spatii; titlurile de sectiune au.
Private Function EsteCheie(ByVal k As String) As Boolean
    EsteCheie = (Len(k) > 0 And InStr(k, " ") = 0 And Not EsteRandSectiune(k))
End Function

Private Function FoaieConfig() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(FOAIE_CONFIG)
    On Error GoTo 0
    If ws Is Nothing Then
        Err.Raise ERR_CONFIG, "Setari", "Lipseste foaia Config. Apasa ""Pregateste foile"" in Panou."
    End If
    Set FoaieConfig = ws
End Function

Private Function FoaieExista(ByVal nume As String) As Boolean
    Dim ws As Object

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(nume)
    FoaieExista = Not ws Is Nothing
End Function

Private Function CitesteConfigV2(ByVal ws As Worksheet) As Object
    Dim d As Object
    Dim v As Variant
    Dim r As Long, ultim As Long
    Dim k As String

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim >= 2 Then
        v = ws.Range(ws.Cells(2, 1), ws.Cells(ultim, 2)).Value
        For r = 1 To UBound(v, 1)
            k = Trim$(CStr(v(r, 1)))
            If Len(k) > 0 Then d(k) = Trim$(CStr(v(r, 2)))
        Next r
    End If
    Set CitesteConfigV2 = d
End Function

' Scrie foaia de la zero, cu valorile vechi unde exista.
Private Sub ScrieConfigNou(ByVal ws As Worksheet, ByVal vechi As Object)
    Dim profile() As String
    Dim it As Variant, k As Variant
    Dim r As Long, c As Long, cExp As Long
    Dim sectiune As String, valoare As String
    Dim scrise As Object

    Tema.StergeForme ws
    ws.Cells.Clear
    On Error Resume Next
    ws.Cells.Validation.Delete
    ws.Cells.FormatConditions.Delete
    On Error GoTo 0

    profile = Split(PROFILE_INITIALE, ";")
    cExp = COL_COMUN + UBound(profile) + 2
    ws.Range(ws.Columns(1), ws.Columns(cExp)).NumberFormat = "@"

    ws.Cells(RAND_CAP_CONFIG, COL_CHEIE).Value = "Cheie"
    ws.Cells(RAND_CAP_CONFIG, COL_COMUN).Value = "Comun"
    For c = 0 To UBound(profile)
        ws.Cells(RAND_CAP_CONFIG, COL_COMUN + 1 + c).Value = profile(c)
    Next c
    ws.Cells(RAND_CAP_CONFIG, cExp).Value = "Explicatie"

    Set scrise = CreateObject("Scripting.Dictionary")
    scrise.CompareMode = vbTextCompare
    r = RAND_CAP_CONFIG

    For Each it In Catalog()
        If it(0) <> sectiune Then
            sectiune = it(0)
            r = r + 1
            ws.Cells(r, COL_CHEIE).Value = TitluSectiune(sectiune)
            ws.Cells(r, cExp).Value = DescriereSectiune(sectiune)
        End If
        r = r + 1
        valoare = it(2)
        If vechi.Exists(it(1)) Then valoare = vechi(it(1))
        ws.Cells(r, COL_CHEIE).Value = it(1)
        ws.Cells(r, COL_COMUN).Value = valoare
        ws.Cells(r, cExp).Value = it(4)
        scrise(it(1)) = True
    Next it

    ' chei vechi pe care catalogul nu le cunoaste: la sfarsit, in ALTELE
    For Each k In vechi.Keys
        If Not scrise.Exists(k) Then
            r = r + 1
            ws.Cells(r, COL_CHEIE).Value = k
            ws.Cells(r, COL_COMUN).Value = vechi(k)
            ws.Cells(r, cExp).Value = "Cheie din versiunea veche, nefolosita de robot."
        End If
    Next k
End Sub

Private Function AdaugaCheiLipsa(ByVal ws As Worksheet) As Boolean
    Dim existente As Object
    Dim it As Variant
    Dim v As Variant
    Dim r As Long, ultim As Long, cExp As Long, poz As Long

    Set existente = CreateObject("Scripting.Dictionary")
    existente.CompareMode = vbTextCompare
    ultim = ws.Cells(ws.Rows.Count, COL_CHEIE).End(xlUp).Row
    For r = RAND_CAP_CONFIG + 1 To ultim
        existente(Trim$(CStr(ws.Cells(r, COL_CHEIE).Value))) = r
    Next r

    cExp = ColoanaExplicatie(ws)
    For Each it In Catalog()
        If Not existente.Exists(it(1)) Then
            poz = PozitieInSectiune(ws, it(0), cExp)
            ws.Rows(poz).Insert
            ws.Cells(poz, COL_CHEIE).Value = it(1)
            ws.Cells(poz, COL_COMUN).Value = it(2)
            ws.Cells(poz, cExp).Value = it(4)
            existente(it(1)) = poz
            AdaugaCheiLipsa = True
        End If
    Next it
End Function

' Randul pe care se insereaza o cheie noua la sfarsitul sectiunii date.
' Daca sectiunea lipseste, o adauga la sfarsitul foii.
Private Function PozitieInSectiune(ByVal ws As Worksheet, ByVal sectiune As String, ByVal cExp As Long) As Long
    Dim r As Long, ultim As Long, rSec As Long

    ultim = ws.Cells(ws.Rows.Count, COL_CHEIE).End(xlUp).Row
    For r = RAND_CAP_CONFIG + 1 To ultim
        If CStr(ws.Cells(r, COL_CHEIE).Value) = TitluSectiune(sectiune) Then
            rSec = r
            Exit For
        End If
    Next r

    If rSec = 0 Then
        ws.Cells(ultim + 1, COL_CHEIE).Value = TitluSectiune(sectiune)
        ws.Cells(ultim + 1, cExp).Value = DescriereSectiune(sectiune)
        PozitieInSectiune = ultim + 2
        Exit Function
    End If

    r = rSec + 1
    Do While r <= ultim
        If EsteRandSectiune(CStr(ws.Cells(r, COL_CHEIE).Value)) Then Exit Do
        r = r + 1
    Loop
    PozitieInSectiune = r
End Function
