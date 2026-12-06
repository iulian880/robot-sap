Attribute VB_Name = "BrowserLogica"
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
'  BrowserLogica - tichetele ServiceNow prin EdgeDriver, DOAR logica pura:
'   - JSON (textul ca sir JSON, valoarea unei chei dintr-un raspuns),
'   - base64 (formularul descarcat vine din pagina ca base64),
'   - facturile pe randuri, versiunea Edge fata de driver,
'   - textele JavaScript rulate in pagina logata (WebDriver execute/async)
'     si corpul inchiderii tichetului.
'
'  Nu atinge foi, Windows sau Excel: se testeaza in LibreOffice
'  (tools/test_browser_logica.py). Legatura cu Edge e in Browser,
'  operatiile cu tichete in Tichete.
'
'  Scripturile intorc mereu UN singur text: "OK<TAB>...", "NIMIC" sau
'  "EROARE<TAB><status HTTP><TAB><mesaj>".
' =====================================================================

Private Const B64 As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
' fetch din pagina logata: sesiunea SSO + codul de siguranta al paginii (g_ck)
Private Const ANTET_JSON As String = "{'Accept':'application/json','X-UserToken':window.g_ck}"
Private Const CALLBACK As String = "var cb=arguments[arguments.length-1];"
Private Const FILTRU_TICHETE_OPEN As String = "active=true^assigned_to=javascript:gs.getUserID()^state=10"
Public Const MARIME_PAGINA_TICHETE As Long = 200
Public Const STARE_OPEN As String = "10"           ' v3.77: starea Open a tichetului (state 10)
' v3.78: tichetul rezolvat candva si redeschis de solicitant. Campurile rezolvarii (despartite prin virgula) raman
' completate dupa redeschidere; pe un tichet niciodata rezolvat sunt goale (proba din 30.11.2026).
Public Const CAMPURI_REZOLVARE As String = "resolved_at"
Public Const MESAJ_REDESCHIS As String = "Reopened ticket by requester, check manually. Ticket skipped"
' v3.78: starea aprobarii ServiceNow (campul approval al tichetului + randurile din sysapproval_approver)
Public Const APROBARE_APROBAT As String = "APROBAT"
Public Const APROBARE_ASTEPTARE As String = "IN_ASTEPTARE"
Public Const APROBARE_NETRIMIS As String = "NETRIMIS"
Public Const APROBARE_RESPINS As String = "RESPINS"
Public Const APROBARE_NECUNOSCUT As String = "NECUNOSCUT"
' v3.78: intrebarea dinainte de Request Approval: 60 s; fara niciun clic = Da (cererea utilizatorului din 30.11.2026)
Public Const SECUNDE_CONFIRMARE_APROBARE As Long = 60
Public Const RASPUNS_TIMEOUT As Long = 32000        ' MessageBoxTimeoutW: nimeni n-a apasat nimic in timp
Private Const RASPUNS_DA As Long = 6                ' vbYes
' v3.79: tichetul are deja Sales Order / Invoice / Credit Note Numbers (de ex. trecut prin Awaiting Info si redeschis):
' nu se proceseaza (cererea utilizatorului din 30.11.2026). Marcajul e in mesajul de oprire si in randul SARIT.
Public Const MARCAJ_NUMERE_PE_TICHET As String = "are deja numere in ServiceNow"
' v3.79 (N5): intrebarea pentru tichetele care nu sunt Open: fara niciun clic in atatea secunde = Nu (tichetul se sare)
Public Const SECUNDE_INTREBARE_STARE As Long = 60
' v3.80: SENTRY MODE (doar citire). Tabelele in care robotul cauta definitia unei liste din Workspace (list-id din link),
' cate pagini de tichete citeste dintr-o lista si categoriile tichetelor gasite.
Public Const SENTRY_TABELE_LISTE As String = "sys_ux_list,sys_ux_my_list"
Public Const SENTRY_MAX_PAGINI As Long = 5
Public Const STARE_NEW As String = "1"
Public Const SENTRY_DE_PROCESAT As String = "DE_PROCESAT"   ' al tau, Open
Public Const SENTRY_NEALOCAT As String = "NEALOCAT"         ' New / Open fara nimeni alocat: cere Assign to me
Public Const SENTRY_NOU_AL_TAU As String = "NOU_AL_TAU"     ' New, deja alocat tie
Public Const SENTRY_REDESCHIS As String = "REDESCHIS"       ' rezolvat candva si redeschis (regula v3.78)
Public Const SENTRY_ALTUL As String = "ALTUL"               ' alocat unui coleg
Public Const SENTRY_IGNORAT As String = "IGNORAT"           ' Awaiting Info, inchis etc.
Private Const DOI_LA_32 As Double = 4294967296#             ' v3.81: GetTickCount trece prin 0 la 2^32 ms (49,7 zile)
' v4.04: pregatirea din timp a tichetelor din coada SENTRY (doar citire). Randuri "numar|sys_updated_on|stare|atasament|text".
Public Const PREG_GATA As String = "GATA"                   ' formular descarcat si recunoscut
Public Const PREG_PROBLEMA As String = "PROBLEMA"           ' robotul s-ar opri la el (de vazut de tine)
Public Const PREG_OCR As String = "OCR"                     ' PDF scanat: OCR-ul lucreaza in fundal
Public Const PREG_EROARE As String = "EROARE"               ' citirea n-a mers (legatura); il face robotul ca de obicei
Public Const PREGATITE_MAX As Long = 4                      ' cererea utilizatorului: cel mult 4 tichete din timp
' v4.09 (PT, comanda blocata de Approval Framework): starea Awaiting Info si comentariul implicit pentru client
' (Config UnblockComentariu; {COMANDA} = numarul comenzii). Textul e al utilizatorului (02.12.2026).
Public Const STARE_AWAITING_INFO As String = "18"
Public Const COMENTARIU_UNBLOCK_IMPLICIT As String = "{COMANDA} please unblock order / contact responsible person to unblock order, thank you!"

' ---------------------------------------------------------------------
'  JSON
' ---------------------------------------------------------------------
' Textul ca sir JSON, cu ghilimele. Cu Replace (liniar): scripturile cu un PDF in base64 au sute de KB.
Public Function JsonText(ByVal s As String) As String
    Dim i As Long

    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbCr, "\r")
    s = Replace(s, vbTab, "\t")
    For i = 0 To 31
        If i <> 9 And i <> 10 And i <> 13 Then
            If InStr(s, Chr$(i)) > 0 Then s = Replace(s, Chr$(i), "\u" & Right$("000" & LCase$(Hex$(i)), 4))
        End If
    Next i
    JsonText = """" & s & """"
End Function

' Valoarea sirului "cheie":"..." (prima aparitie), decodata; "" daca lipseste sau nu e sir.
Public Function JsonValoare(ByVal json As String, ByVal cheie As String) As String
    Dim p As Long, n As Long, q As Long, e As Long
    Dim c As String, r As String

    p = InStr(json, """" & cheie & """")
    If p = 0 Then Exit Function
    p = p + Len(cheie) + 2
    n = Len(json)
    Do While p <= n
        c = Mid$(json, p, 1)
        If c <> " " And c <> ":" And c <> vbTab And c <> vbCr And c <> vbLf Then Exit Do
        p = p + 1
    Loop
    If Mid$(json, p, 1) <> """" Then Exit Function
    p = p + 1
    ' bucati intregi intre escape-uri (Mid$), nu caracter cu caracter: valoarea poate fi un
    ' formular intreg in base64 (sute de mii de caractere)
    Do
        q = InStr(p, json, """")
        If q = 0 Then q = n + 1
        e = InStr(p, json, "\")
        If e = 0 Or e > q Then
            r = r & Mid$(json, p, q - p)
            Exit Do
        End If
        r = r & Mid$(json, p, e - p)
        c = Mid$(json, e + 1, 1)
        p = e + 2
        Select Case c
            Case "n": r = r & vbLf
            Case "r": r = r & vbCr
            Case "t": r = r & vbTab
            Case "b": r = r & Chr$(8)
            Case "f": r = r & Chr$(12)
            Case "u"
                r = r & ChrW$(CLng("&H" & Mid$(json, e + 2, 4)))
                p = e + 6
            Case Else: r = r & c          ' \" \\ \/
        End Select
    Loop
    JsonValoare = r
End Function

' ---------------------------------------------------------------------
'  Base64 (fara MSXML: merge si in LibreOffice). Intoarce un Variant cu un
'  sir de octeti (Byte()): LibreOffice nu accepta functii declarate As Byte().
' ---------------------------------------------------------------------
Public Function Base64Decodeaza(ByVal s As String) As Variant
    Dim c As String
    Dim i As Long, n As Long, k As Long, pad As Long, v As Long, j As Long, x As Long
    Dim b() As Byte

    ' fara copii caracter cu caracter (textul poate avea sute de mii de caractere)
    s = Replace(Replace(Replace(Replace(s, vbCr, ""), vbLf, ""), " ", ""), vbTab, "")
    If Len(s) = 0 Or Len(s) Mod 4 <> 0 Then
        Err.Raise 5, "BrowserLogica", "Text base64 invalid (" & Len(s) & " caractere)."
    End If
    If Right$(s, 2) = "==" Then
        pad = 2
    ElseIf Right$(s, 1) = "=" Then
        pad = 1
    End If
    n = (Len(s) \ 4) * 3 - pad
    ReDim b(0 To n - 1)
    k = 0
    For i = 1 To Len(s) Step 4
        v = 0
        For j = 0 To 3
            c = Mid$(s, i + j, 1)
            v = v * 64
            If c <> "=" Then
                x = InStr(1, B64, c, vbBinaryCompare)
                If x = 0 Then Err.Raise 5, "BrowserLogica", "Text base64 invalid (caracterul '" & c & "')."
                v = v + x - 1
            End If
        Next j
        If k < n Then b(k) = (v \ 65536) And 255
        If k + 1 < n Then b(k + 1) = (v \ 256) And 255
        If k + 2 < n Then b(k + 2) = v And 255
        k = k + 3
    Next i
    Base64Decodeaza = b
End Function

' ---------------------------------------------------------------------
'  Facturile: din lista robotului ({FACTURI}, vbCrLf intre ele) in text
'  cu cate una pe rand (Chr(10)), fara randuri goale si spatii la capete.
' ---------------------------------------------------------------------
Public Function FacturiPeRanduri(ByVal facturi As String) As String
    Dim parti() As String
    Dim i As Long
    Dim r As String, x As String

    facturi = Replace(Replace(facturi, vbCrLf, vbLf), vbCr, vbLf)
    parti = Split(facturi, vbLf)
    For i = LBound(parti) To UBound(parti)
        x = Trim$(parti(i))
        If Len(x) > 0 Then r = r & IIf(Len(r) > 0, vbLf, "") & x
    Next i
    FacturiPeRanduri = r
End Function

' ---------------------------------------------------------------------
'  Versiunea: "Edg/156.0.4314.58" sau "MSEdgeDriver 156.0.4314.58 (...)"
'  -> "156.0.4314.58" (primul sir de cifre cu puncte). Driverul trebuie sa
'  aiba exact versiunea lui Edge.
' ---------------------------------------------------------------------
Public Function VersiuneMajora(ByVal s As String) As String
    Dim i As Long, inceput As Long
    Dim c As String

    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then
            If inceput = 0 Then inceput = i
        ElseIf c = "." And inceput > 0 Then
            ' punct in interiorul versiunii
        ElseIf inceput > 0 Then
            If InStr(Mid$(s, inceput, i - inceput), ".") > 0 Then Exit For
            inceput = 0
        End If
    Next i
    If inceput = 0 Then Exit Function
    VersiuneMajora = Mid$(s, inceput, i - inceput)
    If Right$(VersiuneMajora, 1) = "." Then VersiuneMajora = Left$(VersiuneMajora, Len(VersiuneMajora) - 1)
End Function

Public Function VersiuniPotrivite(ByVal edge As String, ByVal driver As String) As Boolean
    Dim a As String, b As String

    a = VersiuneMajora(edge)
    b = VersiuneMajora(driver)
    VersiuniPotrivite = (Len(a) > 0 And a = b)
End Function

' v3.84: linia de comanda a msedgedriver (calea intre ghilimele, ca sa mearga si cu spatii in ea).
Public Function ComandaDriver(ByVal cale As String, ByVal port As Long) As String
    ComandaDriver = Chr$(34) & Trim$(cale) & Chr$(34) & " --port=" & CStr(port)
End Function

' v3.84: Edge si msedgedriver au versiuni diferite. Driverul ruleaza ascuns (fara fereastra de inchis), deci robotul
' il opreste singur, ca fisierul sa poata fi inlocuit; oprit = False cand nu s-a oprit.
Public Function MesajVersiuniDiferite(ByVal versEdge As String, ByVal versDriver As String, ByVal cale As String, _
                                      ByVal oprit As Boolean) As String
    Dim e As String, m As String

    e = VersiuneMajora(versEdge)
    m = "Edge are versiunea " & e & ", iar msedgedriver " & VersiuneMajora(versDriver) & ". Descarca msedgedriver " & e & _
        " (x64) de pe pagina Microsoft Edge WebDriver, pune-l la " & cale & " si porneste din nou."
    If oprit Then
        m = m & " Robotul a oprit driverul vechi (ruleaza ascuns), ca sa poti inlocui fisierul."
    Else
        m = m & " Driverul vechi inca ruleaza ascuns: opreste-l din Task Manager (msedgedriver.exe) inainte sa inlocuiesti fisierul."
    End If
    MesajVersiuniDiferite = m
End Function

' ---------------------------------------------------------------------
'  Inchiderea tichetului, in doi pasi (ca de mana):
'   1 = Invoice Numbers (sau campul de credit note, camp) + comentariul cu facturile;
'   2 = Resolution notes, Solved, Resolved (API-ul poate ignora State: atunci Propose Solution >
'       Submit din pagina, cu Resolution notes completat de aici si comentariul din fereastra ei).
' ---------------------------------------------------------------------
Public Function CorpInchidere(ByVal facturi As String, ByVal pas As Long, _
                              Optional ByVal camp As String = "invoice_numbers") As String
    Dim j As String

    j = JsonText(FacturiPeRanduri(facturi))
    If Not CampSigur(camp) Then camp = "invoice_numbers"
    If pas = 1 Then
        CorpInchidere = "{""" & camp & """:" & j & ",""comments"":" & j & "}"
    Else
        CorpInchidere = "{""close_notes"":" & j & ",""resolution_code"":""solved"",""state"":""6""}"
    End If
End Function

' ---------------------------------------------------------------------
'  Scripturile JavaScript (WebDriver execute/async: ultimul argument e
'  functia care intoarce rezultatul).
' ---------------------------------------------------------------------
' Ce tichet ia robotul: al tau, activ, Open (state 10), cel mai vechi deschis primul.
Public Function InterogarePrimulTichet() As String
    InterogarePrimulTichet = FILTRU_TICHETE_OPEN & "^ORDERBYopened_at"
End Function

' O pagina din coada Open -> "OK<TAB>URM/GATA<TAB>numere". Al doilea criteriu fixeaza ordinea la date egale.
Public Function ScriptPaginaTicheteOpen(ByVal tabel As String, ByVal offset As Long) As String
    ScriptPaginaTicheteOpen = CALLBACK & _
        "var offset=" & offset & ",limit=" & MARIME_PAGINA_TICHETE & ";" & _
        "fetch('/api/now/table/" & tabel & "?sysparm_query='+encodeURIComponent('" & InterogarePrimulTichet() & _
        "^ORDERBYsys_id')+'&sysparm_fields=number&sysparm_limit='+limit+'&sysparm_offset='+offset," & _
        "{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return;}" & _
        "return r.json().then(function(j){var L=j.result;if(!Array.isArray(L))throw Error('Lista invalida');" & _
        "var nr=L.map(function(t){if(!/^[a-z]{2,}[0-9]{5,}$/i.test(t.number||''))throw Error('Numar tichet invalid');" & _
        "return t.number;});var link=r.headers.get('Link'),total=r.headers.get('X-Total-Count');" & _
        "var next=L.length>=limit;" & _
        "if(link)next=/;\s*rel\s*=\s*\x22?next\b/i.test(link);" & _
        "else if(total&&/^\d+$/.test(total))next=offset+limit<Number(total);" & _
        "cb('OK\t'+(next?'URM':'GATA')+'\t'+nr.join(', '));});})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Primul tichet (InterogarePrimulTichet), cu datele pentru Log:
' "OK<TAB>sys_id<TAB>number<TAB>id atasament<TAB>nume atasament<TAB>deschis<TAB>titlu<TAB>cate sunt<TAB>primele 5
' <TAB>rezolvare<TAB>internal_user<TAB>redeschise sarite" sau "NIMIC<TAB>cate sunt".
' v3.78: dintre primele 5, primul care nu a fost rezolvat si redeschis (CAMPURI_REZOLVARE goale); cele redeschise
' sarite vin la sfarsit, pentru Log (daca sunt toate redeschise, vine primul si robotul il sare).
Public Function ScriptPrimulTichet(ByVal tabel As String) As String
    ScriptPrimulTichet = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "?sysparm_query=" & InterogarePrimulTichet() & _
        "&sysparm_limit=5&sysparm_display_value=all&sysparm_fields=sys_id,number,u_primary_attachment,opened_at,short_description,state," & _
        "internal_user," & CAMPURI_REZOLVARE & "'," & _
        "{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}" & _
        "var n=r.headers.get('X-Total-Count')||'?';return r.json().then(function(j){return {n:n,j:j};});})" & _
        ".then(function(x){if(!x)return;var L=x.j.result||[];if(!L.length){cb('NIMIC\t'+x.n);return;}" & _
        "var c=function(s){return String(s==null?'':s).replace(/[\t\r\n]/g,' ');};" & _
        "var v=function(p,k){return c(p[k]&&p[k].value);};var d=function(p,k){return c(p[k]&&p[k].display_value);};" & _
        JsRezolvare() & _
        "var q=L.filter(function(t){return !re(t);});var p=q.length?q[0]:L[0];" & _
        "var sar=L.filter(re).map(function(t){return d(t,'number');}).join(', ');" & _
        "var lista=L.map(function(t){return d(t,'number')+' ('+d(t,'opened_at')+', '+d(t,'state')+')';}).join('; ');" & _
        "cb('OK\t'+v(p,'sys_id')+'\t'+v(p,'number')+'\t'+v(p,'u_primary_attachment')+'\t'+d(p,'u_primary_attachment')+" & _
        "'\t'+d(p,'opened_at')+'\t'+d(p,'short_description')+'\t'+x.n+'\t'+lista+'\t'+rz(p)+'\t'+d(p,'internal_user')+'\t'+sar);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' v3.78: JavaScript comun pentru tichetele redeschise: rz(p) = valorile campurilor CAMPURI_REZOLVARE despartite prin |,
' re(p) = tichetul are vreun camp al rezolvarii completat (cere functia v(p,k) din script).
Private Function JsRezolvare() As String
    JsRezolvare = "var R='" & CAMPURI_REZOLVARE & "'.split(',');" & _
        "var rz=function(p){return R.map(function(k){return v(p,k);}).join('|');};" & _
        "var re=function(p){return rz(p).replace(/\|/g,'').trim()!=='';};"
End Function

' Intercompany_EP1 (v3.85): Description-ul tichetului (clientul, randurile PO) si campurile de atasament
' (Primary / Secondary / Tertiary Attachment: formularele). -> "OK<TAB>camp=sys_id=nume|...<TAB>description".
' Description cu HTML devine text (randuri cu \n); TAB-urile din el devin spatii.
Public Function ScriptDescriereAtasamente(ByVal tabel As String, ByVal sysId As String) As String
    ScriptDescriereAtasamente = ""
    If Not EsteSysId(sysId) Then Exit Function
    ScriptDescriereAtasamente = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_display_value=all',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var t=j.result||{},a=[];Object.keys(t).forEach(function(k){" & _
        "if(!/attachment/i.test(k))return;var x=t[k];if(!x||typeof x!=='object')return;var id=String(x.value||'');" & _
        "if(!/^[0-9a-f]{32}$/i.test(id))return;var n=String(x.display_value||'').replace(/[\t\r\n|=]/g,' ').trim();" & _
        "a.push(k+'='+id+'='+n);});var d=t.description;" & _
        "if(d&&typeof d==='object')d=(d.display_value!=null&&d.display_value!=='')?d.display_value:d.value;d=String(d==null?'':d);" & _
        "if(/<[a-z!\/][^>]*>/i.test(d)){d=d.replace(/<br\s*\/?>/gi,'\n').replace(/<\/(p|div|li|tr|h\d)>/gi,'\n')" & _
        ".replace(/<li[^>]*>/gi,'- ').replace(/<[^>]*>/g,'');var e=document.createElement('textarea');e.innerHTML=d;d=e.value;}" & _
        "d=d.replace(/\r\n?/g,'\n').replace(/\t/g,' ');cb('OK\t'+a.join('|')+'\t'+d);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Intercompany_EP1 (v3.85): atasamentele formularelor din raspunsul ScriptDescriereAtasamente ("camp=sys_id=nume|..."),
' in ordinea Primary, Secondary, Tertiary, Quaternary, apoi celelalte campuri dupa nume; doar fisierele Excel, fiecare
' sys_id o data. ids / nume / campuri: tablouri 1..n. -> n.
Public Function AtasamenteFormulare(ByVal lista As String, ByRef ids() As String, ByRef nume() As String, _
                                    ByRef campuri() As String) As Long
    Dim parti() As String, p() As String
    Dim rang() As Long
    Dim i As Long, j As Long, n As Long
    Dim id As String, nm As String, cp As String, ext As String
    Dim tmpS As String, tmpL As Long

    If Len(Trim$(lista)) = 0 Then Exit Function
    parti = Split(lista, "|")
    ReDim ids(1 To UBound(parti) + 1)
    ReDim nume(1 To UBound(parti) + 1)
    ReDim campuri(1 To UBound(parti) + 1)
    ReDim rang(1 To UBound(parti) + 1)
    For i = LBound(parti) To UBound(parti)
        p = Split(parti(i) & "==", "=")
        cp = Trim$(p(0))
        id = LCase$(Trim$(p(1)))
        nm = Trim$(p(2))
        ext = LCase$(Mid$(nm, InStrRev(nm, ".") + 1))
        If EsteSysId(id) And InStrRev(nm, ".") > 0 And (ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Or ext = "xlsb") Then
            For j = 1 To n
                If ids(j) = id Then Exit For
            Next j
            If j > n Then
                n = n + 1
                ids(n) = id
                nume(n) = nm
                campuri(n) = cp
                rang(n) = RangAtasament(cp)
            End If
        End If
    Next i
    ' sortare stabila dupa rang, apoi dupa numele campului
    For i = 2 To n
        j = i
        Do While j > 1
            If rang(j - 1) < rang(j) Then Exit Do
            If rang(j - 1) = rang(j) And StrComp(campuri(j - 1), campuri(j), vbTextCompare) <= 0 Then Exit Do
            tmpS = ids(j): ids(j) = ids(j - 1): ids(j - 1) = tmpS
            tmpS = nume(j): nume(j) = nume(j - 1): nume(j - 1) = tmpS
            tmpS = campuri(j): campuri(j) = campuri(j - 1): campuri(j - 1) = tmpS
            tmpL = rang(j): rang(j) = rang(j - 1): rang(j - 1) = tmpL
            j = j - 1
        Loop
    Next i
    AtasamenteFormulare = n
End Function

Private Function RangAtasament(ByVal camp As String) As Long
    Dim c As String

    c = LCase$(camp)
    If InStr(c, "primary") > 0 Then
        RangAtasament = 1
    ElseIf InStr(c, "secondary") > 0 Then
        RangAtasament = 2
    ElseIf InStr(c, "tertiary") > 0 Or InStr(c, "third") > 0 Then
        RangAtasament = 3
    ElseIf InStr(c, "quaternary") > 0 Or InStr(c, "fourth") > 0 Then
        RangAtasament = 4
    ElseIf InStr(c, "quinary") > 0 Or InStr(c, "fifth") > 0 Then
        RangAtasament = 5
    Else
        RangAtasament = 9
    End If
End Function

' ---------------------------------------------------------------------
'  Credit note (v3.40): tichetele cu Service offering de credit note au,
'  in locul campului Invoice Numbers, un camp Credit Note Numbers.
'  ScriptCampuriTichet -> "OK<TAB>service offering<TAB>campurile cu invoice/credit, cu virgula".
'  CampNumere alege campul: credit note -> primul camp cu "credit_note"
'  (gol daca nu e niciunul); altfel invoice_numbers.
' ---------------------------------------------------------------------
Public Function ScriptCampuriTichet(ByVal tabel As String, ByVal sysId As String) As String
    ScriptCampuriTichet = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_display_value=all',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var t=j.result||{};var so=t.service_offering;" & _
        "so=String(so&&so.display_value!=null?so.display_value:(so||'')).replace(/[\t\r\n]/g,' ');" & _
        "var k=Object.keys(t).filter(function(x){return /credit|invoice/i.test(x);}).join(',');cb('OK\t'+so+'\t'+k);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

Public Function CampNumere(ByVal serviceOffering As String, ByVal campuri As String) As String
    Dim c As Variant

    CampNumere = "invoice_numbers"
    If InStr(1, serviceOffering, "credit", vbTextCompare) = 0 Then Exit Function
    ' printre campurile cu "credit_note", cel cu "number" (nu de ex. un camp de motiv)
    CampNumere = ""
    For Each c In Split(campuri, ",")
        If InStr(1, CStr(c), "credit_note", vbTextCompare) > 0 And CampSigur(Trim$(CStr(c))) Then
            If Len(CampNumere) = 0 Then CampNumere = Trim$(CStr(c))
            If InStr(1, CStr(c), "number", vbTextCompare) > 0 Then
                CampNumere = Trim$(CStr(c))
                Exit Function
            End If
        End If
    Next c
End Function

' Numele unui camp ServiceNow intra in JSON: doar litere mici, cifre si _.
Public Function CampSigur(ByVal s As String) As Boolean
    Dim i As Long
    Dim ch As String

    CampSigur = False
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not (ch Like "[a-z0-9_]") Then Exit Function
    Next i
    CampSigur = True
End Function

' Pagina tichetului deschisa: apasa "Propose Solution", apoi "Submit" in fereastra ei (ca de mana).
' Campurile vin completate (Resolution notes din close_notes); daca primul e gol, il completez cu
' facturile. Apasa doar daca pagina arata tichetul numar (campul Number), nu altul. Workspace-ul ServiceNow e facut din componente cu shadow DOM: caut si prin ele.
' doarProba (butonul "Test ServiceNow"): deschide fereastra, gaseste Submit, dar apasa Cancel.
' -> "OK<TAB>..." / "NUGASIT<TAB>ce lipseste" / "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptProposeSolution(ByVal facturi As String, ByVal numar As String, _
                                      Optional ByVal doarProba As Boolean = False) As String
    ScriptProposeSolution = ""
    If Not EsteNumarTichet(numar) Then Exit Function      ' numarul intra in script
    ScriptProposeSolution = CALLBACK & "var F=" & JsonText(FacturiPeRanduri(facturi)) & ";var N=" & JsonText(numar) & ";var P=" & IIf(doarProba, "true", "false") & ";" & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return e.getClientRects&&e.getClientRects().length>0;}" & _
        "function txt(e){return ((e.getAttribute&&e.getAttribute('aria-label'))||e.textContent||'').replace(/\s+/g,' ').trim();}" & _
        "function buton(r,t){var L=toate(r);for(var i=0;i<L.length;i++){var e=L[i];" & _
        "if((e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button'))&&txt(e)===t&&viz(e)&&!e.disabled)return e;}return null;}" & _
        "function dlg(){var L=toate(document);for(var i=L.length-1;i>=0;i--){var e=L[i];var tn=e.tagName||'';" & _
        "if(((e.getAttribute&&e.getAttribute('role')==='dialog')||tn.indexOf('MODAL')>=0)&&viz(e)){var s=buton(e,'Submit');if(s)return {d:e,s:s};}}return null;}" & _
        "function arata(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!viz(e))continue;" & _
        "if((e.tagName==='INPUT'&&e.value===N)||(e.childElementCount===0&&(e.textContent||'').trim()===N))return true;}return false;}" & _
        "var pas=0,t0=Date.now();" & _
        "function bucla(){try{" & _
        "if(pas===0){var b=buton(document,'Propose Solution');var ok=b&&arata();if(ok){b.click();pas=1;t0=Date.now();}" & _
        "else if(Date.now()-t0>30000){cb('NUGASIT\t'+(b?'numarul tichetului '+N+' pe pagina (alt tichet deschis?)':'butonul Propose Solution'));return;}}" & _
        "else if(pas===1&&P){var d=dlg();if(d){var c=buton(d.d,'Cancel');if(c){c.click();cb('OK\tproba: Propose Solution si Submit gasite, am apasat Cancel');}" & _
        "else{cb('NUGASIT\tbutonul Cancel (fereastra Propose Solution a ramas deschisa: inchide-o de mana, NU apasa Submit)');}return;}" & _
        "else if(Date.now()-t0>20000){cb('NUGASIT\tfereastra Propose Solution cu butonul Submit');return;}}" & _
        "else if(pas===1){var d=dlg();if(d){var T=toate(d.d).filter(function(x){return x.tagName==='TEXTAREA'&&viz(x);});" & _
        "if(T.length&&!T[0].value.trim()){T[0].value=F;['input','change'].forEach(function(n){T[0].dispatchEvent(new Event(n,{bubbles:true,composed:true}));});pas=2;}" & _
        "else{d.s.click();cb('OK\tSubmit apasat');return;}}" & _
        "else if(Date.now()-t0>20000){cb('NUGASIT\tfereastra Propose Solution cu butonul Submit');return;}}" & _
        "else{var d2=dlg();if(!d2){cb('NUGASIT\tfereastra Propose Solution s-a inchis');return;}d2.s.click();cb('OK\tSubmit apasat (Resolution notes completat)');return;}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}" & _
        "bucla();"
End Function

' ---------------------------------------------------------------------
'  Diagnostic aprobare (v3.75, doar citire): pentru tichetele JackR_EP1 cu
'  Internal User + aprobare (Initiate Approval). Nu scrie nimic in ServiceNow.
'  ScriptDiagAprobareDate -> "OK<TAB>campuri<TAB>aprobari<TAB>jurnal": campurile tichetului legate de
'  utilizator / aprobare (nume=valoare afisata), inregistrarile din sysapproval_approver si intrarile din
'  jurnal (Activity) cu "approv". O sursa refuzata (ACL) apare ca "EROARE <status>", restul merge.
' ---------------------------------------------------------------------
Public Function ScriptDiagAprobareDate(ByVal tabel As String, ByVal sysId As String) As String
    ScriptDiagAprobareDate = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    ScriptDiagAprobareDate = CALLBACK & "var H={headers:" & ANTET_JSON & "};var S=" & JsonText(sysId) & ";" & _
        "function cur(s){return String(s==null?'':s).replace(/[\t\r\n|;]+/g,' ').replace(/\s+/g,' ').trim().slice(0,160);}" & _
        "function dv(x){return cur(x&&typeof x==='object'?(x.display_value!=null&&x.display_value!==''?x.display_value:x.value):x);}" & _
        "function ia(u){return fetch(u,H).then(function(r){if(!r.ok)return {e:'EROARE '+r.status};" & _
        "return r.json().then(function(j){return {j:j};});}).catch(function(e){return {e:'EROARE '+cur(e)};});}" & _
        "Promise.all([ia('/api/now/table/" & tabel & "/'+S+'?sysparm_display_value=all')," & _
        "ia('/api/now/table/sysapproval_approver?sysparm_display_value=true&sysparm_fields=state,approver,sys_created_on&sysparm_limit=20&sysparm_query='" & _
        "+encodeURIComponent('sysapproval='+S+'^ORdocument_id='+S+'^ORDERBYsys_created_on'))," & _
        "ia('/api/now/table/sys_journal_field?sysparm_fields=element,value,sys_created_on&sysparm_limit=200&sysparm_query='" & _
        "+encodeURIComponent('element_id='+S+'^ORDERBYDESCsys_created_on'))]).then(function(R){" & _
        "var t=R[0].j&&R[0].j.result||{};" & _
        "var a=R[0].e||Object.keys(t).filter(function(k){return /internal|approv|request|caller|contact|user|state/i.test(k);})" & _
        ".map(function(k){return k+'='+dv(t[k]);}).slice(0,40).join(' ; ');" & _
        "var b=R[1].e||(R[1].j.result||[]).map(function(x){return dv(x.state)+' | '+dv(x.approver)+' | '+dv(x.sys_created_on);}).join(' ; ');" & _
        "var c=R[2].e||(R[2].j.result||[]).filter(function(x){return /approv/i.test(dv(x.value));}).slice(0,15)" & _
        ".map(function(x){return dv(x.sys_created_on)+' | '+dv(x.element)+' | '+dv(x.value);}).join(' ; ');" & _
        "cb('OK\t'+(a||'-')+'\t'+(b||'-')+'\t'+(c||'-'));}).catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Pagina tichetului deschisa (doar citire): numarul tichetului pe pagina, butoanele vizibile (cauta
' "Initiate Approval") si textele cu "approv" care nu sunt butoane (de ex. din Activity). deschideFereastra: apasa "Initiate Approval"
' (doar daca pagina arata tichetul numar), citeste fereastra (textele, campurile, casutele, butoanele) si o
' inchide cu Cancel / Close. NICIODATA "Request Approval".
' -> "OK<TAB>pagina<TAB>butoane<TAB>activitate<TAB>fereastra" / "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptDiagAprobarePagina(ByVal numar As String, Optional ByVal deschideFereastra As Boolean = False) As String
    Dim js As String

    ScriptDiagAprobarePagina = ""
    If Not EsteNumarTichet(numar) Then Exit Function      ' numarul intra in script
    ' in bucati: VBA primeste cel mult 24 de continuari ( _) intr-o instructiune (v3.76)
    js = CALLBACK & "var N=" & JsonText(numar) & ";var O=" & IIf(deschideFereastra, "true", "false") & ";" & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return e.getClientRects&&e.getClientRects().length>0;}" & _
        "function cur(s){return String(s==null?'':s).replace(/[\t\r\n|;]+/g,' ').replace(/\s+/g,' ').trim().slice(0,150);}" & _
        "function txt(e){return cur((e.getAttribute&&e.getAttribute('aria-label'))||e.textContent||'');}" & _
        "function esteBtn(e){return e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button');}" & _
        "function unice(a,n){var v={},o=[];a.forEach(function(x){if(x&&!v[x]){v[x]=1;o.push(x);}});return o.slice(0,n);}" & _
        "function butoane(r){return unice(toate(r).filter(function(e){return esteBtn(e)&&viz(e);}).map(txt),80);}" & _
        "function buton(r,t){var L=toate(r);for(var i=0;i<L.length;i++){var e=L[i];if(esteBtn(e)&&viz(e)&&!e.disabled&&txt(e).toLowerCase()===t.toLowerCase())return e;}return null;}" & _
        "function arata(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!viz(e))continue;" & _
        "if((e.tagName==='INPUT'&&e.value===N)||(e.childElementCount===0&&(e.textContent||'').trim()===N))return true;}return false;}" & _
        "function activ(){return unice(toate(document).filter(function(e){return e.childElementCount===0&&viz(e)&&!esteBtn(e)&&" & _
        "!(e.closest&&e.closest('button,[role=button]'))&&/approv/i.test(e.textContent||'');})" & _
        ".map(function(e){return cur(e.textContent);}),15);}"
    js = js & "function dlg(){var L=toate(document);for(var i=L.length-1;i>=0;i--){var e=L[i];var tn=e.tagName||'';" & _
        "if(((e.getAttribute&&e.getAttribute('role')==='dialog')||tn.indexOf('MODAL')>=0)&&viz(e)&&butoane(e).length)return e;}return null;}" & _
        "function ctrl(d){return toate(d).filter(function(e){var r=e.getAttribute&&e.getAttribute('role')||'';" & _
        "return /^(INPUT|TEXTAREA|SELECT)$/.test(e.tagName)||/^(textbox|combobox|checkbox|listbox|option|searchbox)$/.test(r);});}" & _
        "function descrie(d){var C=ctrl(d);var bif=C.filter(function(e){return (e.tagName==='INPUT'&&e.type==='checkbox')||(e.getAttribute&&e.getAttribute('role')==='checkbox');});" & _
        "var T=unice(toate(d).filter(function(e){return e.childElementCount===0&&viz(e);}).map(function(e){return cur(e.textContent);}),40);" & _
        "var K=C.slice(0,30).map(function(e){return cur([e.tagName.toLowerCase(),e.type||(e.getAttribute('role')||''),e.name||e.id||''," & _
        "(e.getAttribute('aria-label')||e.getAttribute('placeholder')||''),(e.checked?'bifat':'')].join(':'));});" & _
        "return 'texte: '+T.join(' / ')+' # campuri: '+K.join(' / ')+' # casute: '+bif.length+' (bifate '+bif.filter(function(e){return e.checked||(e.getAttribute('aria-checked')==='true');}).length+')'+' # butoane: '+butoane(d).join(' / ');}" & _
        "function inchide(d){var c=buton(d,'Cancel');if(!c){var L=toate(d);for(var i=0;i<L.length;i++){var e=L[i];" & _
        "if(esteBtn(e)&&viz(e)&&/^close/i.test(txt(e))){c=e;break;}}}if(c&&!/request approval/i.test(txt(c))){c.click();return true;}return false;}"
    js = js & "var pas=0,t0=Date.now(),t1=0,P='',B='',A='';" & _
        "function bucla(){try{" & _
        "if(pas===0){var ok=arata();if(!ok&&Date.now()-t0<30000){setTimeout(bucla,500);return;}" & _
        "P=ok?'pagina arata '+N:'pagina NU arata '+N;B=butoane(document).join(' / ');A=activ().join(' / ');" & _
        "if(!O){cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\t-');return;}" & _
        "if(!ok){cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\tnu am deschis fereastra: pagina nu arata tichetul '+N);return;}" & _
        "var b=buton(document,'Initiate Approval');if(!b){cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\tbutonul Initiate Approval nu e pe pagina');return;}" & _
        "b.click();pas=1;t0=Date.now();}" & _
        "else if(pas===1){var d=dlg();if(d){pas=2;t1=Date.now();}else if(Date.now()-t0>20000){cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\tfereastra Initiate Approval nu a aparut');return;}}" & _
        "else{var d2=dlg();if(!d2){cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\tfereastra s-a inchis singura');return;}" & _
        "if(Date.now()-t1<3000||(ctrl(d2).length===0&&Date.now()-t1<10000)){setTimeout(bucla,500);return;}" & _
        "var D=descrie(d2);var z=inchide(d2);" & _
        "cb('OK\t'+P+'\t'+B+'\t'+(A||'-')+'\t'+D+(z?' # inchisa cu Cancel/Close':' # NU am gasit Cancel/Close: inchide fereastra de mana, NU apasa Request Approval'));return;}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}" & _
        "bucla();"
    ScriptDiagAprobarePagina = js
End Function

' ---------------------------------------------------------------------
'  v3.78: tichetele redeschise si aprobarea ServiceNow (Initiate Approval)
'  Proba doar de citire din 30.11.2026 (CSM/FSM Configurable Workspace):
'   - tichetul redeschis are state Open, dar resolved_at ramane completat;
'   - campul approval al tichetului: not requested / requested / approved / rejected;
'   - fereastra Initiate Approval: element *MODAL* fara role=dialog, continut in shadow DOM;
'     Approvers = now-typeahead (input.now-typeahead-native-input), optiunile div[role=option]
'     cu "User ID: <user>", pastila li.now-typeahead-pill cu acelasi id; Comments =
'     textarea.now-textarea-field; fisierele = now-grid cu input.sn-grid-checkbox-native,
'     5 pe pagina, nebifate, fara "select all", paginile cu "Next page"; X = "Close dialog".
' ---------------------------------------------------------------------
' Tichetul a fost rezolvat si e din nou deschis: starea nu e inchisa (6 / 3 / 7), dar campurile rezolvarii
' (CAMPURI_REZOLVARE, valorile despartite prin |) sunt completate.
Public Function TichetRedeschis(ByVal stare As String, ByVal rezolvare As String) As Boolean
    If StareTichetInchisa(stare) Then Exit Function
    TichetRedeschis = (Len(Trim$(Replace(rezolvare, "|", ""))) > 0)
End Function

' Starea aprobarii. campAprobare = campul approval al tichetului (valoarea), randuriCitite = s-au putut citi
' randurile din sysapproval_approver, stari = starile lor (cu virgula), stareTichet = state-ul tichetului.
' Fara "approved" robotul nu intra niciodata in SAP:
'   approved -> APROBAT; rejected -> RESPINS; requested -> IN_ASTEPTARE;
'   not requested / gol cu randuri: rejected -> RESPINS, fara approved -> IN_ASTEPTARE, altfel NECUNOSCUT;
'   not requested / gol fara randuri, pe un tichet Open -> NETRIMIS (gol doar daca randurile s-au citit);
'   orice altceva -> NECUNOSCUT (verifici de mana).
Public Function StareAprobare(ByVal campAprobare As String, ByVal randuriCitite As Boolean, ByVal stari As String, _
                              ByVal stareTichet As String) As String
    Dim a As String, s As String

    a = LCase$(Trim$(Replace(campAprobare, "_", " ")))
    s = "," & LCase$(Replace(Replace(stari, " ", ""), "_", "")) & ","
    Select Case a
        Case "approved"
            StareAprobare = APROBARE_APROBAT
        Case "rejected"
            StareAprobare = APROBARE_RESPINS
        Case "requested"
            StareAprobare = APROBARE_ASTEPTARE
        Case "not requested", "not yet requested", ""
            If Len(Replace(s, ",", "")) > 0 Then
                If InStr(s, ",rejected,") > 0 Then
                    StareAprobare = APROBARE_RESPINS
                ElseIf InStr(s, ",approved,") > 0 Then
                    StareAprobare = APROBARE_NECUNOSCUT        ' rand aprobat, dar tichetul nu spune approved
                Else
                    StareAprobare = APROBARE_ASTEPTARE         ' cererea e pe drum
                End If
            ElseIf (randuriCitite Or Len(a) > 0) And Trim$(stareTichet) = STARE_OPEN Then
                StareAprobare = APROBARE_NETRIMIS
            Else
                StareAprobare = APROBARE_NECUNOSCUT
            End If
        Case Else
            StareAprobare = APROBARE_NECUNOSCUT
    End Select
End Function

' Internal User-ul tichetului (valoarea afisata) e unul din numele din Config (AprobareInternalUser; v3.83: mai multe
' nume despartite prin ";"), fara diferente de litere mari si spatii. Intrarile goale se sar; gol in Config = niciun
' tichet nu cere aprobare.
Public Function InternalUserPotrivit(ByVal internalUser As String, ByVal configurat As String) As Boolean
    Dim parti As Variant
    Dim i As Long
    Dim a As String, b As String

    a = SpatiiSimple(LCase$(internalUser))
    If Len(a) = 0 Then Exit Function
    parti = Split(configurat, ";")
    For i = LBound(parti) To UBound(parti)
        b = SpatiiSimple(LCase$(CStr(parti(i))))
        If Len(b) > 0 And b = a Then
            InternalUserPotrivit = True
            Exit Function
        End If
    Next i
End Function

' v3.83: doua liste de nume din Config ("a; b"), unite: intai numele din prima, apoi cele noi din a doua, fiecare o
' singura data (fara diferente de litere mari si spatii), cu "; " intre ele. Intrarile goale se sar. La import,
' AprobareInternalUser = lista veche unita cu cea presetata, ca sa nu se piarda un nume adaugat in versiunea noua.
Public Function UnesteListaNume(ByVal a As String, ByVal b As String) As String
    Dim parti As Variant
    Dim i As Long
    Dim vazute As String, rez As String, nume As String

    parti = Split(a & ";" & b, ";")
    vazute = ";"
    For i = LBound(parti) To UBound(parti)
        nume = SpatiiSimple(CStr(parti(i)))
        If Len(nume) > 0 Then
            If InStr(vazute, ";" & LCase$(nume) & ";") = 0 Then
                vazute = vazute & LCase$(nume) & ";"
                If Len(rez) > 0 Then rez = rez & "; "
                rez = rez & nume
            End If
        End If
    Next i
    UnesteListaNume = rez
End Function

' User ID-ul aprobatorului (Config AprobareApprover): doar litere, cifre, punct, minus, underscore (intra in script).
Public Function ApproverSigur(ByVal s As String) As Boolean
    Dim i As Long

    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 40 Then Exit Function
    For i = 1 To Len(s)
        If InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789._-", Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    ApproverSigur = True
End Function

' Raspunsul la intrebarea dinainte de Request Approval: Da sau niciun clic in SECUNDE_CONFIRMARE_APROBARE (timeout)
' = trimite; Nu (sau fereastra inchisa) = nu trimite.
Public Function TrimiteDupaRaspuns(ByVal raspuns As Long) As Boolean
    TrimiteDupaRaspuns = (raspuns = RASPUNS_DA Or raspuns = RASPUNS_TIMEOUT)
End Function

' Pentru Log: de unde a venit decizia de trimitere.
Public Function SursaRaspunsAprobare(ByVal raspuns As Long) As String
    If raspuns = RASPUNS_DA Then
        SursaRaspunsAprobare = "confirmat de tine (Da)"
    ElseIf raspuns = RASPUNS_TIMEOUT Then
        SursaRaspunsAprobare = "fara raspuns in " & SECUNDE_CONFIRMARE_APROBARE & " s: trimis automat"
    Else
        SursaRaspunsAprobare = "refuzat de tine (Nu)"
    End If
End Function

' Comentariul din fereastra Initiate Approval: textul din Config (AprobareComentariu), cu {CLIENT} = numarul clientului.
Public Function TextComentariuAprobare(ByVal sablon As String, ByVal client As String) As String
    TextComentariuAprobare = Trim$(Replace(sablon, "{CLIENT}", Trim$(client)))
End Function

Private Function SpatiiSimple(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, vbTab, " "), ChrW$(160), " "))   ' v3.83: ChrW = NBSP pe orice pagina de cod
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    SpatiiSimple = s
End Function

' Starea aprobarii (doar citire): campul approval si state ale tichetului, starile randurilor din sysapproval_approver.
' -> "OK<TAB>approval<TAB>OK sau EROARE <status><TAB>starile cu virgula<TAB>state" / "EROARE<TAB>status<TAB>mesaj".
Public Function ScriptAprobareStare(ByVal tabel As String, ByVal sysId As String) As String
    ScriptAprobareStare = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    ScriptAprobareStare = CALLBACK & "var H={headers:" & ANTET_JSON & "};var S=" & JsonText(sysId) & ";" & _
        "function cur(s){return String(s==null?'':s).replace(/[\t\r\n,]+/g,' ').trim();}" & _
        "function ia(u){return fetch(u,H).then(function(r){if(!r.ok)return {e:'EROARE '+r.status,s:r.status};" & _
        "return r.json().then(function(j){return {j:j};});}).catch(function(e){return {e:'EROARE '+cur(e),s:0};});}" & _
        "Promise.all([ia('/api/now/table/" & tabel & "/'+S+'?sysparm_fields=approval,state')," & _
        "ia('/api/now/table/sysapproval_approver?sysparm_fields=state&sysparm_limit=50&sysparm_query='" & _
        "+encodeURIComponent('sysapproval='+S+'^ORdocument_id='+S))]).then(function(R){" & _
        "if(R[0].e){cb('EROARE\t'+R[0].s+'\t'+R[0].e);return;}var t=R[0].j.result||{};" & _
        "var L=R[1].e?'':(R[1].j.result||[]).map(function(x){return cur(x.state);}).join(',');" & _
        "cb('OK\t'+cur(t.approval)+'\t'+(R[1].e||'OK')+'\t'+L+'\t'+cur(t.state));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' JavaScript comun ferestrei Initiate Approval: cautare prin shadow DOM, doar elemente vizibile; fer(s) = fereastra
' *MODAL* vizibila care contine un element vizibil s; scrie(el, text) = textul ca tastat (evenimentele input / keyup).
Private Function JsPaginaAprobare(ByVal numar As String) As String
    Dim js As String

    js = "var N=" & JsonText(numar) & ";" & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return !!(e&&e.getClientRects&&e.getClientRects().length>0);}" & _
        "function cur(s){return String(s==null?'':s).replace(/[\t\r\n|]+/g,' ').replace(/\s+/g,' ').trim().slice(0,150);}" & _
        "function txt(e){return cur((e&&e.getAttribute&&e.getAttribute('aria-label'))||(e&&e.textContent)||'');}" & _
        "function esteBtn(e){return e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button');}" & _
        "function sel(r,s){return toate(r).filter(function(e){return e.matches&&e.matches(s)&&viz(e);});}" & _
        "function buton(r,t){var L=toate(r);for(var i=0;i<L.length;i++){var e=L[i];" & _
        "if(esteBtn(e)&&viz(e)&&!e.disabled&&txt(e).toLowerCase()===t.toLowerCase())return e;}return null;}" & _
        "function arata(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!viz(e))continue;" & _
        "if((e.tagName==='INPUT'&&e.value===N)||(e.childElementCount===0&&(e.textContent||'').trim()===N))return true;}return false;}"
    js = js & "function fer(cu){var L=toate(document);for(var i=L.length-1;i>=0;i--){var e=L[i];" & _
        "if((e.tagName||'').indexOf('MODAL')>=0&&viz(e)&&sel(e,cu).length)return e;}return null;}" & _
        "function scrie(el,val){var P=el.tagName==='TEXTAREA'?window.HTMLTextAreaElement.prototype:window.HTMLInputElement.prototype;" & _
        "var d=Object.getOwnPropertyDescriptor(P,'value');el.focus();if(d&&d.set)d.set.call(el,val);else el.value=val;" & _
        "['input','change'].forEach(function(t){el.dispatchEvent(new Event(t,{bubbles:true,composed:true}));});" & _
        "el.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,composed:true,key:String(val).slice(-1)}));}"
    JsPaginaAprobare = js
End Function

' Initiate Approval FARA trimitere: apasa butonul (doar daca pagina arata tichetul numar si nu arata deja o aprobare:
' campul Approval cu alta valoare decat Not Yet Requested), alege aprobatorul (optiunea cu "User ID: <approver>", verificata in pastila cu acelasi id), scrie
' comentariul si bifeaza toate fisierele, pe toate paginile, apoi le verifica inca o data de la pagina 1.
' Fereastra ramane deschisa. NICIODATA Request Approval (il apasa doar ScriptAprobareTrimite).
' -> "GATA<TAB>optiunea aleasa<TAB>id<TAB>fisiere bifate<TAB>pagini" | "DEJA<TAB>motiv"
'    | "NUGASIT<TAB>ce lipseste<TAB>fereastra deschisa DA/NU" | "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptAprobarePregateste(ByVal numar As String, ByVal approver As String, ByVal comentariu As String) As String
    Dim js As String

    ScriptAprobarePregateste = ""
    If Not EsteNumarTichet(numar) Or Not ApproverSigur(approver) Then Exit Function
    js = CALLBACK & JsPaginaAprobare(numar) & "var A=" & JsonText(Trim$(approver)) & ";var C=" & JsonText(comentariu) & ";" & _
        "var TI='input.now-typeahead-native-input',CB='input.sn-grid-checkbox-native[type=checkbox]';" & _
        "var re=new RegExp('User ID:\\s*'+A+'(?![A-Za-z0-9])','i');" & _
        "var pas=0,t0=Date.now(),m=null,id='',opt='',ids={},nB=0,pag=1,prim='',prev='',vB=0;" & _
        "function nugasit(ce){cb('NUGASIT\t'+ce+'\t'+(fer(TI)?'DA':'NU'));}" & _
        "function cheie(){return sel(m,CB).map(function(c){return c.id;}).join(',');}" & _
        "function urm(){var L=sel(m,'button[aria-label=""Next page""]');return L.length?L[0]:null;}" & _
        "function ultima(b){return !b||b.disabled||/(^|\s)is-disabled(\s|$)/.test(b.className||'')||b.getAttribute('aria-disabled')==='true';}" & _
        "function bifeaza(){sel(m,CB).forEach(function(c){if(!c.checked)c.click();if(c.checked&&!ids[c.id]){ids[c.id]=1;nB++;}});}" & _
        "function pagina1(){var L=sel(m,'a.sn-pagination-btn').filter(function(a){return /^1 - Page 1$/.test((a.getAttribute('aria-label')||'').trim());});return L.length?L[0]:null;}" & _
        "function frunze(re){return toate(document).some(function(e){return e.childElementCount===0&&viz(e)&&re.test((e.textContent||'').trim());});}" & _
        "function areAprobare(){return frunze(/^Approval:?$/)&&!frunze(/^Not Yet Requested$/i);}" & _
        "function pastile(){return sel(m,'li.now-typeahead-pill').filter(function(l){return id?l.id===id:true;});}"
    js = js & "function bucla(){try{" & _
        "if(pas===0){if(!arata()){if(Date.now()-t0<30000){setTimeout(bucla,500);return;}nugasit('pagina nu arata tichetul '+N);return;}" & _
        "if(areAprobare()){cb('DEJA\tpagina tichetului are deja campul Approval');return;}" & _
        "var b=buton(document,'Initiate Approval');if(!b){nugasit('butonul Initiate Approval');return;}b.click();pas=1;t0=Date.now();}" & _
        "else if(pas===1){m=fer(TI);if(m){scrie(sel(m,TI)[0],A);pas=2;t0=Date.now();}else if(Date.now()-t0>20000){nugasit('fereastra Initiate Approval');return;}}" & _
        "else if(pas===2){var O=sel(document,'div[role=option]').filter(function(o){return re.test(cur(o.textContent));});" & _
        "if(O.length){id=O[0].id||'';opt=cur(O[0].textContent);['mousedown','mouseup'].forEach(function(t){" & _
        "O[0].dispatchEvent(new MouseEvent(t,{bubbles:true,composed:true}));});O[0].click();pas=3;t0=Date.now();}" & _
        "else if(Date.now()-t0>45000){nugasit('aprobatorul '+A+' in lista Approvers');return;}}" & _
        "else if(pas===3){var P=pastile();if(P.length===1){var ta=sel(m,'textarea.now-textarea-field')[0];" & _
        "if(!ta){nugasit('campul Comments');return;}scrie(ta,C);if(ta.value!==C){nugasit('comentariul nu a ramas in Comments');return;}pas=4;t0=Date.now();}" & _
        "else if(Date.now()-t0>10000){nugasit('aprobatorul '+A+' ales, dar nu apare (o singura data) in Approvers');return;}}" & _
        "else if(pas===4){if(!sel(m,CB).length){if(Date.now()-t0>15000){nugasit('lista de fisiere (niciun fisier)');return;}}" & _
        "else{prim=cheie();bifeaza();var u=urm();if(!ultima(u)){prev=cheie();u.click();pas=5;t0=Date.now();}else{pas=7;}}}" & _
        "else if(pas===5){if(cheie()!==prev&&sel(m,CB).length){pag++;bifeaza();if(pag>30){nugasit('prea multe pagini de fisiere');return;}" & _
        "var u2=urm();if(!ultima(u2)){prev=cheie();u2.click();t0=Date.now();}else{var p1=pagina1();" & _
        "if(!p1){nugasit('pagina 1 a fisierelor');return;}p1.click();pas=6;t0=Date.now();}}" & _
        "else if(Date.now()-t0>15000){nugasit('pagina '+(pag+1)+' a fisierelor');return;}}"
    js = js & "else if(pas===6){if(cheie()===prim){pas=7;}else if(Date.now()-t0>15000){nugasit('intoarcerea la pagina 1 a fisierelor');return;}}" & _
        "else if(pas===7){var V=sel(m,CB);for(var i=0;i<V.length;i++){if(!V[i].checked){nugasit('fisierul '+V[i].id+' a ramas nebifat');return;}}" & _
        "vB+=V.length;var u3=urm();if(!ultima(u3)){prev=cheie();u3.click();pas=8;t0=Date.now();}" & _
        "else{if(vB!==nB){nugasit('fisiere bifate '+nB+', verificate '+vB);return;}" & _
        "if(!buton(m,'Request Approval')){nugasit('butonul Request Approval (inactiv)');return;}" & _
        "if(pastile().length!==1||!sel(m,'textarea.now-textarea-field')[0]||sel(m,'textarea.now-textarea-field')[0].value!==C){nugasit('Approvers / Comments s-au schimbat');return;}" & _
        "cb('GATA\t'+opt+'\t'+id+'\t'+nB+'\t'+pag);return;}}" & _
        "else if(pas===8){if(cheie()!==prev&&sel(m,CB).length){pas=7;}else if(Date.now()-t0>15000){nugasit('verificarea paginii urmatoare');return;}}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}bucla();"
    ScriptAprobarePregateste = js
End Function

' Request Approval in fereastra pregatita de ScriptAprobarePregateste (doar daca pagina arata tichetul numar,
' Approvers are o pastila si Comments nu e gol), apoi asteapta sa se inchida fereastra.
' -> "OK<TAB>trimis" | "NUGASIT<TAB>motiv" | "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptAprobareTrimite(ByVal numar As String) As String
    ScriptAprobareTrimite = ""
    If Not EsteNumarTichet(numar) Then Exit Function
    ScriptAprobareTrimite = CALLBACK & JsPaginaAprobare(numar) & _
        "var TI='input.now-typeahead-native-input';var pas=0,t0=Date.now(),m=null;" & _
        "function bucla(){try{" & _
        "if(pas===0){m=fer(TI);if(!m){cb('NUGASIT\tfereastra Initiate Approval nu e deschisa');return;}" & _
        "if(!arata()){cb('NUGASIT\tpagina nu arata tichetul '+N);return;}" & _
        "if(sel(m,'li.now-typeahead-pill').length!==1){cb('NUGASIT\tApprovers nu are exact un aprobator');return;}" & _
        "var ta=sel(m,'textarea.now-textarea-field')[0];if(!ta||!ta.value.trim()){cb('NUGASIT\tComments e gol');return;}" & _
        "var b=buton(m,'Request Approval');if(!b){cb('NUGASIT\tbutonul Request Approval (inactiv)');return;}b.click();pas=1;t0=Date.now();}" & _
        "else{if(!fer(TI)){cb('OK\ttrimis');return;}if(Date.now()-t0>30000){cb('NUGASIT\tfereastra a ramas deschisa dupa Request Approval');return;}}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}bucla();"
End Function

' Inchide fereastra Initiate Approval cu X (Close dialog), apoi Discard Changes daca apare. NICIODATA Request Approval.
' -> "OK<TAB>inchisa" | "OK<TAB>nicio fereastra" | "NUGASIT<TAB>motiv" | "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptAprobareInchide() As String
    ScriptAprobareInchide = CALLBACK & JsPaginaAprobare("") & _
        "var X='button[aria-label=""Close dialog""]',TI='input.now-typeahead-native-input';var pas=0,t0=Date.now(),dc=0;" & _
        "function bucla(){try{" & _
        "if(pas===0){var m=fer(TI)||fer(X);if(!m){cb('OK\tnicio fereastra');return;}var b=sel(m,X)[0];" & _
        "if(!b||/request approval/i.test(txt(b))){cb('NUGASIT\tbutonul X (Close dialog)');return;}b.click();pas=1;t0=Date.now();}" & _
        "else{var d=buton(document,'Discard Changes');if(d&&!dc){d.click();dc=1;}" & _
        "if(!fer(TI)&&!d){cb('OK\tinchisa');return;}if(Date.now()-t0>10000){cb('NUGASIT\tfereastra nu s-a inchis');return;}}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}bucla();"
End Function

' State-ul tichetului (dupa Submit). -> "OK<TAB>state".
Public Function ScriptStareTichet(ByVal tabel As String, ByVal sysId As String) As String
    ScriptStareTichet = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_fields=state',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(j)cb('OK\t'+j.result.state);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' "Continua de la pasul" (v3.36): sys_id-ul tichetului dupa numarul lui (din Rezultate).
' -> "OK<TAB>sys_id" sau "NIMIC". Numarul intra in script: doar litere si cifre (altfel "").
Public Function ScriptTichetDupaNumar(ByVal tabel As String, ByVal numar As String) As String
    ScriptTichetDupaNumar = ""
    If Not EsteNumarTichet(numar) Then Exit Function
    ScriptTichetDupaNumar = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "?sysparm_query=number=" & numar & "&sysparm_limit=1&sysparm_fields=sys_id'," & _
        "{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var L=j.result||[];cb(L.length?'OK\t'+L[0].sys_id:'NIMIC');})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Tichet ales dupa numar (v3.46): tot ce trebuie pentru rulare, ca la ScriptPrimulTichet:
' "OK<TAB>sys_id<TAB>number<TAB>id atasament<TAB>nume atasament<TAB>stare<TAB>stare afisata<TAB>titlu<TAB>assigned_to
' <TAB>rezolvare<TAB>internal_user" (v3.78: rezolvare = CAMPURI_REZOLVARE cu |, pentru TichetRedeschis)
' sau "NIMIC". In lista Open, se verifica din nou starea si proprietarul. Numar nesigur -> "".
Public Function ScriptTichetDupaNumarComplet(ByVal tabel As String, ByVal numar As String, _
                                             Optional ByVal doarOpenPropriu As Boolean = False) As String
    Dim interogare As String

    ScriptTichetDupaNumarComplet = ""
    If Not EsteNumarTichet(numar) Then Exit Function
    interogare = "number=" & numar
    If doarOpenPropriu Then interogare = interogare & "^" & FILTRU_TICHETE_OPEN
    ScriptTichetDupaNumarComplet = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "?sysparm_query=" & interogare & "&sysparm_limit=1" & _
        "&sysparm_display_value=all&sysparm_fields=sys_id,number,u_primary_attachment,state,short_description,assigned_to," & _
        "internal_user," & CAMPURI_REZOLVARE & "'," & _
        "{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var L=j.result||[];if(!L.length){cb('NIMIC');return;}" & _
        "var c=function(s){return String(s==null?'':s).replace(/[\t\r\n]/g,' ');};" & _
        "var v=function(p,k){return c(p[k]&&p[k].value);};var d=function(p,k){return c(p[k]&&p[k].display_value);};" & _
        JsRezolvare() & _
        "var p=L[0];cb('OK\t'+v(p,'sys_id')+'\t'+v(p,'number')+'\t'+v(p,'u_primary_attachment')+'\t'+d(p,'u_primary_attachment')+" & _
        "'\t'+v(p,'state')+'\t'+d(p,'state')+'\t'+d(p,'short_description')+'\t'+d(p,'assigned_to')+'\t'+rz(p)+'\t'+d(p,'internal_user'));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Numarul scris de utilizator: fara spatii, cu litere mari; "" daca nu e un numar de tichet.
Public Function NumarTichetCurat(ByVal s As String) As String
    s = UCase$(Trim$(s))
    If EsteNumarTichet(s) Then NumarTichetCurat = s Else NumarTichetCurat = ""
End Function

' Lista de tichete scrisa de utilizator (separate prin spatiu, virgula, ;, tab sau rand nou):
' intoarce numerele valide (fara dubluri, cu litere mari) unite cu ", "; "" daca e goala sau
' daca apare vreun cuvant care nu e numar de tichet valid.
Public Function ListaTicheteCurata(ByVal s As String) As String
    Dim i As Long
    Dim ch As String, tok As String, rez As String

    s = s & " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = "," Or ch = ";" Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            If Len(tok) > 0 Then
                tok = UCase$(tok)
                If Not EsteNumarTichet(tok) Then
                    ListaTicheteCurata = ""
                    Exit Function
                End If
                If InStr(1, ", " & rez & ", ", ", " & tok & ", ", vbTextCompare) = 0 Then
                    rez = rez & IIf(Len(rez) > 0, ", ", "") & tok
                End If
                tok = ""
            End If
        Else
            tok = tok & ch
        End If
    Next i
    ListaTicheteCurata = rez
End Function

Public Function NumarTicheteInLista(ByVal s As String) As Long
    Dim lista As String

    lista = ListaTicheteCurata(s)
    If Len(lista) = 0 Then Exit Function
    NumarTicheteInLista = UBound(Split(lista, ", ")) + 1
End Function

Public Function PrimulTichetDinLista(ByVal s As String) As String
    Dim lista As String
    Dim p As Long

    lista = ListaTicheteCurata(s)
    If Len(lista) = 0 Then Exit Function
    p = InStr(lista, ", ")
    If p > 0 Then PrimulTichetDinLista = Left$(lista, p - 1) Else PrimulTichetDinLista = lista
End Function

Public Function RestTicheteDinLista(ByVal s As String, Optional ByVal faraTichet As String = "") As String
    Dim lista As String, tinta As String, rez As String, el As String
    Dim p() As String
    Dim i As Long

    lista = ListaTicheteCurata(s)
    If Len(lista) = 0 Then Exit Function
    tinta = UCase$(Trim$(faraTichet))
    If Len(tinta) = 0 Then tinta = PrimulTichetDinLista(lista)
    p = Split(lista, ", ")
    For i = LBound(p) To UBound(p)
        el = Trim$(p(i))
        If Len(el) > 0 And StrComp(el, tinta, vbTextCompare) <> 0 Then
            rez = rez & IIf(Len(rez) > 0, ", ", "") & el
        End If
    Next i
    RestTicheteDinLista = rez
End Function

' v3.77: tichetele din lista de dupa primele n (cele procesate deja); "" = nu mai e niciunul.
Public Function TicheteDupa(ByVal s As String, ByVal n As Long) As String
    Dim lista As String, rez As String
    Dim p() As String
    Dim i As Long

    lista = ListaTicheteCurata(s)
    If Len(lista) = 0 Then Exit Function
    p = Split(lista, ", ")
    If n < 0 Then n = 0
    For i = LBound(p) + n To UBound(p)
        rez = rez & IIf(Len(rez) > 0, ", ", "") & Trim$(p(i))
    Next i
    TicheteDupa = rez
End Function

' v3.77: intrebarea butonului "Continua lista": tichetul la care s-a oprit lista si tichetele ramase.
' opritInca = tichetul a ramas oprit (nu l-ai terminat cu Continua de la pasul): se sare, cu detaliile in Log si Rezultate.
Public Function IntrebareContinuaLista(ByVal oprit As String, ByVal rest As String, ByVal opritInca As Boolean) As String
    Dim n As Long, s As String

    rest = ListaTicheteCurata(rest)
    n = NumarTicheteInLista(rest)
    oprit = Trim$(oprit)
    If Len(oprit) = 0 Then
        ' v3.79: lista oprita dupa un tichet terminat (in pauza dintre tichete sau dupa inchidere): nu se sare nimic
        s = "Lista s-a oprit dupa un tichet terminat: nu sar peste niciun tichet." & vbCrLf & vbCrLf
    ElseIf opritInca Then
        s = "Sar peste tichetul " & oprit & ": ramane nerezolvat. Ce s-a facut pana la oprire (pasul, starea tichetului, " & _
            "comenzi si facturi deja create) e in Log si in Rezultate (randul OPRIT)." & vbCrLf & vbCrLf
    Else
        s = "Tichetul " & oprit & " s-a terminat." & vbCrLf & vbCrLf
    End If
    s = s & "Continui lista cu " & n & IIf(n = 1, " tichet", " tichete") & ": " & rest & "." & vbCrLf & vbCrLf & _
        "Inainte: lasa SAP la SAP Easy Access (fara ferestre deschise peste el)." & vbCrLf & vbCrLf & "Continui?"
    IntrebareContinuaLista = s
End Function

' Eticheta scurta pentru Panou (fara virgula sau ;, ca sa incapa si in Optiuni): "AFC0002854" sau "AFC0002854 (+2)".
Public Function EtichetaTicheteAlese(ByVal s As String) As String
    Dim lista As String
    Dim n As Long

    lista = ListaTicheteCurata(s)
    If Len(lista) = 0 Then Exit Function
    n = UBound(Split(lista, ", ")) + 1
    If n <= 1 Then
        EtichetaTicheteAlese = lista
    Else
        EtichetaTicheteAlese = PrimulTichetDinLista(lista) & " (+" & (n - 1) & ")"
    End If
End Function

' Motivul unei opriri pe un tichet din lista, pe un singur rand scurt pentru popup-ul final.
Public Function MotivScurtTichet(ByVal descr As String) As String
    Dim s As String
    Dim p As Long

    s = Replace(Replace(Trim$(descr), vbCrLf, vbLf), vbCr, vbLf)
    p = InStr(s, " (dupa ")
    If p > 0 And Right$(s, 11) = " de rulare)" Then s = Left$(s, p - 1)
    p = InStr(s, vbLf & vbLf)
    If p > 0 Then s = Left$(s, p - 1)
    s = Replace(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If Len(s) > 180 Then s = Left$(s, 177) & "..."
    MotivScurtTichet = s
End Function

' Starile in care un tichet nu se mai proceseaza: 6 Resolved, 3 Closed, 7 Cancelled.
Public Function StareTichetInchisa(ByVal stare As String) As Boolean
    Select Case Trim$(stare)
        Case "6", "3", "7"
            StareTichetInchisa = True
        Case Else
            StareTichetInchisa = False
    End Select
End Function

' v3.77: tichetul e Open (state 10)? Altfel (de ex. 18 Awaiting Info, 1 New) robotul intreaba inainte sa-l proceseze.
Public Function StareTichetOpen(ByVal stare As String) As Boolean
    StareTichetOpen = (Trim$(stare) = STARE_OPEN)
End Function

' v3.77: intrebarea pentru un tichet care nu e Open (Da = il procesez, Nu = il sar). urmatorul = tichetul de dupa
' el din lista ("" = e ultimul sau nu e o lista).
Public Function IntrebareStareTichet(ByVal numar As String, ByVal stare As String, ByVal titlu As String, _
                                     ByVal urmatorul As String) As String
    Dim s As String

    stare = Trim$(stare)
    If Len(stare) = 0 Then stare = "(necunoscuta)"
    s = "Tichetul " & Trim$(numar) & " are starea " & stare & ", nu Open." & vbCrLf
    If Len(Trim$(titlu)) > 0 Then s = s & "Titlu: " & Left$(Trim$(titlu), 120) & vbCrLf
    s = s & vbCrLf & "Confirmi procesarea lui, desi nu e Open?" & vbCrLf & vbCrLf & "Da = il procesez acum." & vbCrLf
    If Len(Trim$(urmatorul)) > 0 Then
        s = s & "Nu = il sar si trec la urmatorul tichet din lista (" & Trim$(urmatorul) & ")."
    Else
        s = s & "Nu = il sar (nu intru in SAP)."
    End If
    s = s & vbCrLf & vbCrLf & "Daca nu apesi nimic in " & SECUNDE_INTREBARE_STARE & " s, il sar (ca la Nu)."   ' v3.79 (N5)
    IntrebareStareTichet = s
End Function

' v3.79 (N3): valoarea unui camp al tichetului -> "OK<TAB>valoare" (tab-urile scoase). Camp nesigur sau sys_id nevalid = "".
Public Function ScriptValoareCamp(ByVal tabel As String, ByVal sysId As String, ByVal camp As String) As String
    ScriptValoareCamp = ""
    If Not EsteSysId(sysId) Or Not CampSigur(camp) Then Exit Function
    ScriptValoareCamp = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_fields=" & camp & "',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var x=(j.result||{})['" & camp & "'];" & _
        "cb('OK\t'+String(x==null?'':x).replace(/\t/g,' '));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' v3.79 (N3): campul numerelor de pe tichet are deja exact facturile date (aceleasi numere, in orice ordine si cu orice
' separatori)? Atunci prima scriere a inchiderii (numerele + comentariul vazut de client) s-a facut deja: nu se repeta.
Public Function AceleasiFacturi(ByVal valoareTichet As String, ByVal facturi As String) As Boolean
    Dim a As String, b As String

    a = NumereSortate(valoareTichet)
    b = NumereSortate(facturi)
    AceleasiFacturi = (Len(b) > 0 And a = b)
End Function

' Numerele (siruri de cifre) dintr-un text, sortate si unice, despartite prin virgula.
Private Function NumereSortate(ByVal s As String) As String
    Dim lista() As String, n As Long, i As Long, j As Long
    Dim cur As String, ch As String, tmp As String, k As Long

    ReDim lista(0 To 0)
    s = s & " "
    For k = 1 To Len(s)
        ch = Mid$(s, k, 1)
        If ch Like "[0-9]" Then
            cur = cur & ch
        ElseIf Len(cur) > 0 Then
            For i = 0 To n - 1
                If lista(i) = cur Then Exit For
            Next i
            If i = n Then
                ReDim Preserve lista(0 To n)
                lista(n) = cur
                n = n + 1
            End If
            cur = ""
        End If
    Next k
    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If lista(j) < lista(i) Then
                tmp = lista(i): lista(i) = lista(j): lista(j) = tmp
            End If
        Next j
    Next i
    If n > 0 Then
        ReDim Preserve lista(0 To n - 1)
        NumereSortate = Join(lista, ",")
    End If
End Function

' v3.79: raspunsul la intrebarea pentru un tichet care nu e Open: doar Da il proceseaza; Nu sau niciun clic = sarit.
Public Function ProceseazaDupaRaspunsStare(ByVal raspuns As Long) As Boolean
    ProceseazaDupaRaspunsStare = (raspuns = RASPUNS_DA)
End Function

' v3.79: campurile cu numere ale tichetului, completate ("camp=valoare|camp=valoare", din ScriptNumereTichet) ->
' "camp: valoare; camp: valoare" pentru mesaje; "" = niciun numar pe tichet.
Public Function NumerePeTichet(ByVal campuri As String) As String
    Dim p As Variant, q() As String
    Dim s As String

    For Each p In Split(campuri, "|")
        q = Split(CStr(p) & "=", "=")
        If Len(Trim$(q(0))) > 0 And Len(Trim$(q(1))) > 0 Then
            s = s & IIf(Len(s) > 0, "; ", "") & Trim$(q(0)) & ": " & Trim$(q(1))
        End If
    Next p
    NumerePeTichet = s
End Function

' v3.79: mesajul de oprire / randul SARIT pentru un tichet cu numere deja completate in ServiceNow.
Public Function MesajNumerePeTichet(ByVal numar As String, ByVal numere As String) As String
    MesajNumerePeTichet = "Tichetul " & Trim$(numar) & " " & MARCAJ_NUMERE_PE_TICHET & " (" & Left$(Trim$(numere), 150) & _
                          "): nu il procesez. Verifica-l de mana (de ex. redeschis dupa Awaiting Info). Tichet sarit"
End Function

' v3.79: campurile cu numere ale tichetului (Sales Order / Invoice / Credit Note Numbers: numele se termina in
' number sau numbers), doar cele completate -> "OK<TAB>camp=valoare|camp=valoare" (gol = niciunul).
Public Function ScriptNumereTichet(ByVal tabel As String, ByVal sysId As String) As String
    ScriptNumereTichet = ""
    If Not EsteSysId(sysId) Then Exit Function
    ScriptNumereTichet = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_display_value=all',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var t=j.result||{},o=[];Object.keys(t).forEach(function(k){" & _
        "if(!/(sales_?order|invoice|credit_?note)[a-z_]*numbers?$/i.test(k))return;var x=t[k];" & _
        "if(x&&typeof x==='object')x=(x.display_value!=null&&x.display_value!=='')?x.display_value:x.value;" & _
        "x=String(x==null?'':x).replace(/[\t\r\n|=]/g,' ').trim();if(x)o.push(k+'='+x);});cb('OK\t'+o.join('|'));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Eroare de pornire browser / msedgedriver / autentificare ServiceNow: opreste imediat lista de tichete,
' ca sa nu incerce restul tichetelor cu aceeasi eroare si sa nu goleasca TichetAles.
Public Function OpresteListaLaEroare(ByVal sursa As String, ByVal descr As String) As Boolean
    Dim d As String

    If StrComp(Trim$(sursa), "Browser", vbTextCompare) <> 0 Then Exit Function
    d = LCase$(descr)
    OpresteListaLaEroare = (InStr(d, "msedgedriver") > 0 Or InStr(d, "msedge.exe") > 0 Or _
                            InStr(d, "servicenowurl") > 0 Or InStr(d, "nu pare logata") > 0 Or _
                            InStr(d, "nu raspunde dupa") > 0)
End Function

' Binder Spares (v3.47): toate atasamentele tichetului (ca "Download all").
' -> "OK<TAB><n><TAB><sys_id>|<file_name><TAB>..." ; sys_id nesigur -> "". Tab-urile si | din nume devin spatii.
Public Function ScriptListaAtasamente(ByVal tabel As String, ByVal sysId As String, Optional ByVal numeFisier As String = "") As String
    Dim filtru As String

    ScriptListaAtasamente = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    If Len(numeFisier) > 0 Then
        If Not NumeFisierSigur(numeFisier) Then Exit Function
        filtru = "^file_name=" & numeFisier
    End If
    ScriptListaAtasamente = CALLBACK & _
        "fetch('/api/now/attachment?sysparm_query=table_name=" & tabel & "^table_sys_id=" & sysId & filtru & _
        "&sysparm_fields=sys_id,file_name&sysparm_limit=100',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;if(!Array.isArray(j.result))throw Error('Lista de atasamente invalida');var L=j.result;" & _
        "var c=function(s){return String(s==null?'':s).replace(/[\t\r\n|]/g,' ');};" & _
        "cb(['OK',L.length].concat(L.map(function(a){return c(a.sys_id)+'|'+c(a.file_name);})).join('\t'));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Numar de tichet: litere (cel putin 2), apoi cifre (cel putin 5), nimic altceva (AFC0002854).
Public Function EsteNumarTichet(ByVal s As String) As Boolean
    Dim i As Long, nLitere As Long, nCifre As Long
    Dim ch As String

    EsteNumarTichet = False
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z]" Then
            If nCifre > 0 Then Exit Function
            nLitere = nLitere + 1
        ElseIf ch Like "[0-9]" Then
            nCifre = nCifre + 1
        Else
            Exit Function
        End If
    Next i
    EsteNumarTichet = (nLitere >= 2 And nCifre >= 5)
End Function

' Atasamentul: numele lui si continutul ca base64. -> "OK<TAB>file_name<TAB>base64".
Public Function ScriptDescarcaAtasament(ByVal sysIdAtasament As String) As String
    Dim baza As String

    baza = "/api/now/attachment/" & sysIdAtasament
    ScriptDescarcaAtasament = CALLBACK & _
        "fetch('" & baza & "',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok)throw r.status;return r.json();})" & _
        ".then(function(m){var n=m.result.file_name;" & _
        "return fetch('" & baza & "/file',{headers:{'X-UserToken':window.g_ck}})" & _
        ".then(function(r){if(!r.ok)throw r.status;return r.arrayBuffer();})" & _
        ".then(function(b){var u=new Uint8Array(b),s='',i;for(i=0;i<u.length;i+=32768){" & _
        "s+=String.fromCharCode.apply(null,u.subarray(i,i+32768));}cb('OK\t'+n+'\t'+btoa(s));});})" & _
        ".catch(function(e){cb('EROARE\t'+(typeof e==='number'?e:0)+'\t'+e);});"
End Function

' Modificarea unui tichet (corpJson = obiect JSON valid). -> "OK<TAB>state".
Public Function ScriptActualizeaza(ByVal tabel As String, ByVal sysId As String, ByVal corpJson As String) As String
    ScriptActualizeaza = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_fields=state',{method:'PATCH',headers:" & _
        "{'Accept':'application/json','Content-Type':'application/json','X-UserToken':window.g_ck}," & _
        "body:JSON.stringify(" & corpJson & ")})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(j)cb('OK\t'+j.result.state);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' EP1 Spares (v3.48): ataseaza un PDF la tichet (factura, binder-ul final), ca butonul de atasare.
' base64 = continutul fisierului. -> "OK<TAB>sys_id atasament"; sys_id nesigur, nume cu alte
' caractere decat litere, cifre, spatiu si _ - . ( ) sau base64 nevalid -> "".
Public Function ScriptAtaseazaFisier(ByVal tabel As String, ByVal sysId As String, _
                                     ByVal numeFisier As String, ByVal base64 As String) As String
    ScriptAtaseazaFisier = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    If Not NumeFisierSigur(numeFisier) Or Not Base64Sigur(base64) Then Exit Function
    ScriptAtaseazaFisier = CALLBACK & _
        "var s=atob('" & base64 & "'),u=new Uint8Array(s.length),i;for(i=0;i<s.length;i++)u[i]=s.charCodeAt(i);" & _
        "fetch('/api/now/attachment/file?table_name=" & tabel & "&table_sys_id=" & sysId & _
        "&file_name='+encodeURIComponent('" & numeFisier & "'),{method:'POST',headers:" & _
        "{'Accept':'application/json','Content-Type':'application/pdf','X-UserToken':window.g_ck},body:u})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(j)cb('OK\t'+j.result.sys_id);})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' EP1 Spares (v3.48): tichetul pe Awaiting Info (state 18) cu un comentariu (credit limit).
' -> "OK<TAB>state" (starea de dupa: daca API-ul o ignora, ramane cea veche); sys_id nesigur -> "".
Public Function ScriptAwaitingInfo(ByVal tabel As String, ByVal sysId As String, ByVal comentariu As String) As String
    ScriptAwaitingInfo = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    ScriptAwaitingInfo = ScriptActualizeaza(tabel, sysId, _
        "{""state"":""18"",""comments"":" & JsonText(comentariu) & "}")
End Function

' ---------------------------------------------------------------------
'  v4.09 (PT): comanda blocata de Approval Framework (VF01 nu a facturat).
'  Ca de mana (utilizatorul, 02.12.2026): Sales Order Numbers = comanda,
'  comentariul "<comanda> please unblock order / ...", apoi Mark as Awaiting Info
'  in pagina tichetului (tichetul trece pe Awaiting Info). v4.10: butonul e
'  Mark as Awaiting Info (utilizatorul, 02.12.2026; in v4.09 Request Info).
' ---------------------------------------------------------------------
' Campurile tichetului cu "sales_order" / "salesorder" in nume -> "OK<TAB>camp1,camp2" (gol = niciunul).
Public Function ScriptCampuriSalesOrder(ByVal tabel As String, ByVal sysId As String) As String
    ScriptCampuriSalesOrder = ""
    If Not EsteSysId(sysId) Or Not CampSigur(tabel) Then Exit Function
    ScriptCampuriSalesOrder = CALLBACK & _
        "fetch('/api/now/table/" & tabel & "/" & sysId & "?sysparm_display_value=all',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return null;}return r.json();})" & _
        ".then(function(j){if(!j)return;var t=j.result||{};" & _
        "cb('OK\t'+Object.keys(t).filter(function(x){return /sales_?order/i.test(x);}).join(','));})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
End Function

' Campul Sales Order Numbers dintre cele gasite (despartite prin virgula), de preferat cel cu "number"; "" = niciunul.
Public Function CampSalesOrder(ByVal campuri As String) As String
    Dim c As Variant
    Dim s As String

    CampSalesOrder = ""
    For Each c In Split(campuri, ",")
        s = Trim$(CStr(c))
        If CampSigur(s) And (InStr(1, s, "sales_order", vbTextCompare) > 0 Or InStr(1, s, "salesorder", vbTextCompare) > 0) Then
            If Len(CampSalesOrder) = 0 Then CampSalesOrder = s
            If InStr(1, s, "number", vbTextCompare) > 0 Then
                CampSalesOrder = s
                Exit Function
            End If
        End If
    Next c
End Function

' Comentariul pentru client: textul din Config (UnblockComentariu), {COMANDA} = numarul comenzii. Text gol = cel
' implicit; fara {COMANDA}, numarul vine in fata textului.
Public Function TextComentariuUnblock(ByVal sablon As String, ByVal comanda As String) As String
    Dim s As String, nr As String

    s = Trim$(sablon)
    nr = Trim$(comanda)
    If Len(s) = 0 Then s = COMENTARIU_UNBLOCK_IMPLICIT
    If InStr(1, s, "{COMANDA}", vbTextCompare) > 0 Then
        s = Replace(Replace(s, "{COMANDA}", nr), "{comanda}", nr)
    Else
        s = nr & " " & s
    End If
    TextComentariuUnblock = Trim$(s)
End Function

' Corpul PATCH: Sales Order Numbers (camp) = comanda + comentariul (vazut de client). State il schimba Mark as Awaiting Info din
' pagina (API-ul il ignora). Camp nesigur -> "".
Public Function CorpComandaBlocata(ByVal camp As String, ByVal comanda As String, ByVal comentariu As String) As String
    CorpComandaBlocata = ""
    If Not CampSigur(camp) Then Exit Function
    CorpComandaBlocata = "{""" & camp & """:" & JsonText(Trim$(comanda)) & ",""comments"":" & JsonText(comentariu) & "}"
End Function

' Pagina tichetului deschisa (Tichete.ArataTichet): apasa butonul vizibil "Mark as Awaiting Info", doar daca pagina arata
' tichetul numar (ca la Propose Solution). Fereastra = element role=dialog / *MODAL* vizibil, cu un buton sau un camp de
' text, care nu contine butonul Mark as Awaiting Info al paginii. Daca apare una: butonul ei de confirmare
' (Submit, OK, Mark as Awaiting Info, Save, Confirm, Send; niciodata Cancel). Campul de text gol din fereastra il completez
' cu comentariul doar daca e obligatoriu (fara buton activ, required) sau daca fereastra nu s-a inchis dupa confirmare.
' Fara fereastra in 8 s = gata. Nu asteapta starea: o citeste Tichete prin API.
' -> "OK<TAB>ce s-a apasat" / "NUGASIT<TAB>ce lipseste" / "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptMarkAwaitingInfo(ByVal numar As String, ByVal comentariu As String) As String
    Dim js As String

    ScriptMarkAwaitingInfo = ""
    If Not EsteNumarTichet(numar) Then Exit Function      ' numarul intra in script
    js = CALLBACK & "var N=" & JsonText(numar) & ";var C=" & JsonText(comentariu) & ";" & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return e.getClientRects&&e.getClientRects().length>0;}" & _
        "function txt(e){return ((e.getAttribute&&e.getAttribute('aria-label'))||e.textContent||'').replace(/\s+/g,' ').trim();}" & _
        "function buton(r,t){var L=toate(r);t=t.toLowerCase();for(var i=0;i<L.length;i++){var e=L[i];" & _
        "if((e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button'))&&txt(e).toLowerCase()===t&&viz(e)&&!e.disabled)return e;}return null;}" & _
        "var RB=null;function dlg(){var L=toate(document);for(var i=L.length-1;i>=0;i--){var e=L[i],tn=e.tagName||'';" & _
        "if(((e.getAttribute&&e.getAttribute('role')==='dialog')||tn.indexOf('MODAL')>=0)&&viz(e)){" & _
        "if(RB&&toate(e).indexOf(RB)>=0)continue;if(conf(e)||camp(e)||buton(e,'Cancel'))return e;}}return null;}" & _
        "function arata(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!viz(e))continue;" & _
        "if((e.tagName==='INPUT'&&e.value===N)||(e.childElementCount===0&&(e.textContent||'').trim()===N))return true;}return false;}" & _
        "var OK=['Submit','OK','Mark as Awaiting Info','Save','Confirm','Send'];" & _
        "function conf(d){for(var i=0;i<OK.length;i++){var b=buton(d,OK[i]);if(b)return b;}return null;}" & _
        "function camp(d){var T=toate(d).filter(function(x){return x.tagName==='TEXTAREA'&&viz(x)&&!x.disabled&&!x.readOnly;});return T.length?T[0]:null;}" & _
        "function oblig(t){return t.required||(t.getAttribute&&t.getAttribute('aria-required')==='true');}" & _
        "function scrie(t){t.value=C;['input','change'].forEach(function(n){t.dispatchEvent(new Event(n,{bubbles:true,composed:true}));});}"
    js = js & "var pas=0,t0=Date.now(),scris=false,ales='';" & _
        "function bucla(){try{" & _
        "if(pas===0){var b=buton(document,'Mark as Awaiting Info');RB=b;" & _
        "if(dlg()){cb('NUGASIT\to fereastra era deja deschisa pe pagina (inchide-o de mana)');return;}" & _
        "if(b&&arata()){b.click();pas=1;t0=Date.now();}" & _
        "else if(Date.now()-t0>30000){cb('NUGASIT\t'+(b?'numarul tichetului '+N+' pe pagina (alt tichet deschis?)':'butonul Mark as Awaiting Info'));return;}}" & _
        "else if(pas===1){var d=dlg();" & _
        "if(!d){if(Date.now()-t0>8000){cb('OK\tMark as Awaiting Info apasat (fara fereastra)');return;}}" & _
        "else{var s=conf(d),t=camp(d);" & _
        "if(t&&!scris&&!t.value.trim()&&(!s||oblig(t))){scrie(t);scris=true;}" & _
        "else if(s){ales=txt(s);s.click();pas=2;t0=Date.now();}" & _
        "else if(Date.now()-t0>20000){cb('NUGASIT\tbutonul de confirmare din fereastra Mark as Awaiting Info (fereastra a ramas deschisa: termin-o de mana)');return;}}}" & _
        "else{var d2=dlg();if(!d2){cb('OK\tMark as Awaiting Info apasat, apoi '+ales+' in fereastra lui'+(scris?' (cu comentariul)':''));return;}" & _
        "var t2=camp(d2);if(t2&&!scris&&!t2.value.trim()){scrie(t2);scris=true;pas=1;}" & _
        "else if(Date.now()-t0>15000){cb('NUGASIT\tfereastra Mark as Awaiting Info a ramas deschisa dupa '+ales+' (ii lipseste un camp obligatoriu?)');return;}}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}" & _
        "bucla();"
    ScriptMarkAwaitingInfo = js
End Function

' Numele unui fisier atasat: doar litere, cifre, spatiu si _ - . ( ) (intra intr-un sir JavaScript).
Public Function NumeFisierSigur(ByVal s As String) As Boolean
    Dim i As Long

    If Len(Trim$(s)) = 0 Or Len(s) > 200 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "[A-Za-z0-9 _.()-]") Then Exit Function
    Next i
    NumeFisierSigur = True
End Function

Private Function Base64Sigur(ByVal s As String) As Boolean
    Dim i As Long

    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "[A-Za-z0-9+/=]") Then Exit Function
    Next i
    Base64Sigur = True
End Function

' ---------------------------------------------------------------------
'  sys_id ServiceNow: exact 32 de caractere hexazecimale (intra in adrese
'  si in scripturi, deci nu se accepta altceva).
' ---------------------------------------------------------------------
Public Function EsteSysId(ByVal s As String) As Boolean
    Dim i As Long
    Dim c As String

    If Len(s) <> 32 Then Exit Function
    For i = 1 To 32
        c = LCase$(Mid$(s, i, 1))
        If Not ((c >= "0" And c <= "9") Or (c >= "a" And c <= "f")) Then Exit Function
    Next i
    EsteSysId = True
End Function

' Mesajul pentru un rezultat "EROARE<TAB><status><TAB><mesaj>" al unui script.
Public Function MesajEroareTichet(ByVal rezultat As String) As String
    Dim p() As String
    Dim status As String, mesaj As String

    p = Split(rezultat & vbTab & vbTab, vbTab)
    status = Trim$(p(1))
    mesaj = Trim$(p(2))
    Select Case status
        Case "401", "403"
            MesajEroareTichet = "Sesiunea ServiceNow a expirat sau nu ai drept: deschide Edge-ul robotului si verifica logarea (HTTP " & _
                                status & " " & mesaj & ")."
        Case "0", ""
            MesajEroareTichet = "Pagina nu a putut vorbi cu ServiceNow: " & mesaj & "."
        Case Else
            MesajEroareTichet = "ServiceNow a raspuns cu o eroare (HTTP " & status & " " & mesaj & ")."
    End Select
End Function

' ---------------------------------------------------------------------
'  Starea logarii in pagina deschisa: "DA|..." cand pagina are codul g_ck,
'  altfel "NU|...". Dupa | vin datele pentru diagnostic: tipul lui g_ck,
'  statusul unei citiri din tabelul tichetelor (cu sesiunea paginii),
'  calea paginii si document.readyState.
' ---------------------------------------------------------------------
Public Function ScriptStareLogare(ByVal tabel As String) As String
    ScriptStareLogare = CALLBACK & _
        "var ck=typeof window.g_ck;var ok=(ck==='string'&&window.g_ck.length>0)?'DA':'NU';" & _
        "var info=function(a){return ok+'|g_ck='+ck+'|api='+a+'|'+location.pathname+'|'+document.readyState;};" & _
        "fetch('/api/now/table/" & tabel & "?sysparm_limit=1&sysparm_fields=sys_id',{headers:{'Accept':'application/json'}})" & _
        ".then(function(r){cb(info(r.status));}).catch(function(e){cb(info('EROARE '+e));});"
End Function

' ---------------------------------------------------------------------
'  Lista de siruri "cheie":["a","b"] (de ex. ferestrele WebDriver) ca
'  Variant cu un sir de texte; lista goala sau lipsa -> Array() (UBound -1).
'  Sirurile nu contin escape-uri (id-uri de ferestre).
' ---------------------------------------------------------------------
Public Function JsonLista(ByVal json As String, ByVal cheie As String) As Variant
    Dim p As Long, q As Long, sf As Long
    Dim tot As String

    JsonLista = Array()
    p = InStr(json, """" & cheie & """")
    If p = 0 Then Exit Function
    p = InStr(p + Len(cheie) + 2, json, "[")
    If p = 0 Then Exit Function
    sf = InStr(p, json, "]")
    If sf = 0 Then Exit Function
    Do
        p = InStr(p, json, """")
        If p = 0 Or p > sf Then Exit Do
        q = InStr(p + 1, json, """")
        If q = 0 Or q > sf Then Exit Do
        tot = tot & IIf(Len(tot) > 0, Chr$(1), "") & Mid$(json, p + 1, q - p - 1)
        p = q + 1
    Loop
    If Len(tot) > 0 Then JsonLista = Split(tot, Chr$(1))
End Function

' ---------------------------------------------------------------------
'  Config ServiceNowUrl poate fi doar serverul (https://x.com) sau link-ul
'  listei tale de tichete (https://x.com/now/cwf/agent/list/...).
'  AdresaBaza = serverul (pentru API); PaginaTichete = pagina deschisa in Edge.
' ---------------------------------------------------------------------
Public Function AdresaBaza(ByVal url As String) As String
    Dim p As Long

    url = Trim$(url)
    p = InStr(url, "://")
    If p > 0 Then p = InStr(p + 3, url, "/")
    If p > 0 Then url = Left$(url, p - 1)
    AdresaBaza = url
End Function

Public Function PaginaTichete(ByVal url As String) As String
    Dim baza As String

    url = Trim$(url)
    baza = AdresaBaza(url)
    If Len(url) > Len(baza) + 1 Then
        PaginaTichete = url
    Else
        PaginaTichete = baza & "/now/cwf/agent/home"
    End If
End Function

' ---------------------------------------------------------------------
'  Rularea incepe in browser (tichetul), nu in SAP? Atunci SAP nu se
'  deschide la pornire: sistemul il alege abia formularul din tichet.
' ---------------------------------------------------------------------
Public Function IncepeInBrowser(ByVal fereastra As String, ByVal actiune As String) As Boolean
    IncepeInBrowser = (UCase$(Trim$(fereastra)) = "WEB" Or UCase$(Trim$(actiune)) = "TICHET_DESCHIDE")
End Function

' =====================================================================
'  v3.80: SENTRY MODE (doar citire). Listele tale din Workspace: link-urile
'  din Config SentryListe, filtrul fiecareia (din link sau din definitia
'  listei, prin API), tichetele lor si categoria fiecaruia (SENTRY_*).
' =====================================================================
' Link-urile din text (despartite prin spatiu, rand nou, tab sau ;), doar http(s), fara dubluri, unite cu vbLf.
Public Function LinkuriSentry(ByVal s As String) As String
    Dim p As Variant
    Dim i As Long
    Dim t As String, r As String

    s = Replace(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " "), ";", " ")
    p = Split(s, " ")
    For i = LBound(p) To UBound(p)
        t = Trim$(CStr(p(i)))
        If LCase$(Left$(t, 8)) = "https://" Or LCase$(Left$(t, 7)) = "http://" Then
            If InStr(1, vbLf & r & vbLf, vbLf & t & vbLf, vbBinaryCompare) = 0 Then
                If Len(r) > 0 Then r = r & vbLf
                r = r & t
            End If
        End If
    Next i
    LinkuriSentry = r
End Function

' Id-ul listei din link (.../list-id/<32 hex>), cu litere mici; "" daca lipseste sau nu e un sys_id intreg.
Public Function ListIdDinLink(ByVal url As String) As String
    Dim p As Long
    Dim id As String, dupa As String

    p = InStr(1, url, "/list-id/", vbTextCompare)
    If p = 0 Then Exit Function
    id = LCase$(Mid$(url, p + 9, 32))
    dupa = Mid$(url, p + 41, 1)
    If Len(dupa) > 0 And InStr("/?#&", dupa) = 0 Then Exit Function
    If EsteSysId(id) Then ListIdDinLink = id
End Function

' Filtrul pus in lista: Workspace il tine in link (.../__state__/b64~<base64 cu JSON>, cheia "query"). "" = fara filtru
' in link (sau nu se poate citi: base64 stricat, caractere in afara ASCII).
Public Function FiltruDinLink(ByVal url As String) As String
    Dim p As Long, q As Long, i As Long
    Dim b As String, json As String
    Dim octeti As Variant

    p = InStr(1, url, "__state__/b64~", vbTextCompare)
    If p = 0 Then Exit Function
    b = Mid$(url, p + 14)
    q = 1
    Do While q <= Len(b)
        If InStr(1, B64 & "-_=%", Mid$(b, q, 1), vbBinaryCompare) = 0 Then Exit Do
        q = q + 1
    Loop
    b = Replace(Replace(Replace(Replace(Left$(b, q - 1), "%3D", "="), "%3d", "="), "-", "+"), "_", "/")
    If InStr(b, "%") > 0 Then Exit Function
    b = Replace(b, "=", "")
    If Len(b) Mod 4 = 1 Or Len(b) < 4 Then Exit Function
    Do While Len(b) Mod 4 <> 0
        b = b & "="
    Loop
    On Error GoTo Gata
    octeti = Base64Decodeaza(b)
    For i = LBound(octeti) To UBound(octeti)
        If octeti(i) < 32 Or octeti(i) > 126 Then Exit Function
        json = json & Chr$(octeti(i))
    Next i
    FiltruDinLink = FiltruSigur(JsonValoare(json, "query"))
Gata:
End Function

' Un filtru (encoded query) intra intr-un script doar fara caractere de control si de cel mult 4000 de caractere.
Public Function FiltruSigur(ByVal s As String) As String
    Dim i As Long
    Dim t As String

    t = Trim$(s)
    If Len(t) = 0 Or Len(t) > 4000 Then Exit Function
    For i = 1 To Len(t)
        If AscW(Mid$(t, i, 1)) < 32 Then Exit Function
    Next i
    FiltruSigur = t
End Function

' Definitia listei din Workspace dupa id, doar citire: incearca pe rand tabelele SENTRY_TABELE_LISTE.
' -> "OK<TAB>tabelul listei<TAB>tabelul tichetelor<TAB>filtrul<TAB>titlul<TAB>incercari<TAB>cheile randului"
'    sau "NUGASIT<TAB>incercari" (de ex. "sys_ux_list 404; sys_ux_my_list 403", pentru Log).
Public Function ScriptDefinitieLista(ByVal listId As String) As String
    If Not EsteSysId(listId) Then Exit Function
    ScriptDefinitieLista = CALLBACK & _
        "var T='" & SENTRY_TABELE_LISTE & "'.split(','),st=[];" & _
        "var c=function(s){return String(s==null?'':s).replace(/[\t\r\n]/g,' ');};" & _
        "var un=function(i){if(i>=T.length){cb('NUGASIT\t'+st.join('; '));return;}" & _
        "fetch('/api/now/table/'+T[i]+'/" & LCase$(listId) & "?sysparm_exclude_reference_link=true',{headers:" & ANTET_JSON & "})" & _
        ".then(function(r){if(!r.ok){st.push(T[i]+' '+r.status);un(i+1);return;}" & _
        "return r.json().then(function(j){var x=(j&&j.result)||{};var k=Object.keys(x).join(',');" & _
        "if(typeof x.condition!=='string'||typeof x.table!=='string'){st.push(T[i]+' 200 fara condition/table (chei: '+k+')');" & _
        "un(i+1);return;}st.push(T[i]+' 200');" & _
        "cb('OK\t'+T[i]+'\t'+c(x.table)+'\t'+c(x.condition)+'\t'+c(x.title||x.name||'')+'\t'+st.join('; ')+'\t'+k);});})" & _
        ".catch(function(e){st.push(T[i]+' EROARE '+e);un(i+1);});};un(0);"
End Function

' Tichetele unei liste, doar citire: utilizatorul curent (sys_user), apoi cel mult SENTRY_MAX_PAGINI pagini din tabel,
' cu filtrul listei, cel mai vechi deschis primul.
' -> "OK<TAB>cate<TAB>mai sunt (DA/NU)<TAB>rand<TAB>rand..." cu rand = "numar|sys_id|state|alocare|rezolvare|opened_at|
'    sys_updated_on" (alocare: EU, gol = nimeni, ALTUL = un coleg) sau "EROARE<TAB>status<TAB>mesaj".
Public Function ScriptTicheteSentry(ByVal tabel As String, ByVal filtru As String) As String
    Dim js As String, f As String

    f = FiltruSigur(filtru)
    If Len(f) = 0 Or Not CampSigur(tabel) Then Exit Function
    js = CALLBACK & "var H=" & ANTET_JSON & ",L=" & MARIME_PAGINA_TICHETE & ",M=" & SENTRY_MAX_PAGINI & ",rows=[],eu='';" & _
        "var q=" & JsonText(f) & "+'^ORDERBYopened_at^ORDERBYsys_id';var R='" & CAMPURI_REZOLVARE & "'.split(',');" & _
        "var c=function(s){return String(s==null?'':s).replace(/[\t\r\n|]/g,' ').trim();};"
    js = js & "var pag=function(o,k){fetch('/api/now/table/" & tabel & "?sysparm_query='+encodeURIComponent(q)+" & _
        "'&sysparm_fields=number,sys_id,state,assigned_to,opened_at,sys_updated_on,'+R.join(',')+" & _
        "'&sysparm_exclude_reference_link=true&sysparm_limit='+L+'&sysparm_offset='+o,{headers:H})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return;}" & _
        "return r.json().then(function(j){var X=j.result;if(!Array.isArray(X))throw Error('Lista invalida');" & _
        "X.forEach(function(t){if(!/^[a-z]{2,}[0-9]{5,}$/i.test(t.number||'')||!/^[0-9a-f]{32}$/i.test(t.sys_id||''))" & _
        "throw Error('Tichet invalid in lista');var a=c(t.assigned_to);" & _
        "rows.push([t.number,t.sys_id,c(t.state),a===''?'':(a===eu?'EU':'ALTUL')," & _
        "R.map(function(n){return c(t[n]);}).join(' ').trim(),c(t.opened_at),c(t.sys_updated_on)].join('|'));});" & _
        "var next=X.length>=L;if(next&&k+1<M){pag(o+L,k+1);return;}" & _
        "cb('OK\t'+rows.length+'\t'+(next?'DA':'NU')+(rows.length?'\t'+rows.join('\t'):''));});})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});};"
    js = js & "fetch('/api/now/table/sys_user?sysparm_query='+encodeURIComponent('sys_id=javascript:gs.getUserID()')+" & _
        "'&sysparm_fields=sys_id&sysparm_limit=1',{headers:H})" & _
        ".then(function(r){if(!r.ok){cb('EROARE\t'+r.status+'\t'+r.statusText);return;}" & _
        "return r.json().then(function(j){var u=(j.result||[])[0];eu=(u&&u.sys_id)||'';" & _
        "if(!/^[0-9a-f]{32}$/i.test(eu))throw Error('Nu stiu utilizatorul curent');pag(0,0);});})" & _
        ".catch(function(e){cb('EROARE\t0\t'+e);});"
    ScriptTicheteSentry = js
End Function

' Categoria unui tichet din liste (SENTRY_*): al unui coleg = ALTUL; rezolvat candva si redeschis = REDESCHIS (v3.78);
' al tau Open = DE_PROCESAT; New al tau = NOU_AL_TAU; New sau Open fara nimeni alocat = NEALOCAT; restul = IGNORAT.
Public Function CategorieSentry(ByVal stare As String, ByVal alocare As String, ByVal rezolvare As String) As String
    Dim st As String, al As String

    st = Trim$(stare)
    al = UCase$(Trim$(alocare))
    If al = "ALTUL" Then
        CategorieSentry = SENTRY_ALTUL
    ElseIf TichetRedeschis(st, rezolvare) Then
        CategorieSentry = SENTRY_REDESCHIS
    ElseIf st = STARE_OPEN And al = "EU" Then
        CategorieSentry = SENTRY_DE_PROCESAT
    ElseIf st = STARE_NEW And al = "EU" Then
        CategorieSentry = SENTRY_NOU_AL_TAU
    ElseIf (st = STARE_NEW Or st = STARE_OPEN) And Len(al) = 0 Then
        CategorieSentry = SENTRY_NEALOCAT
    Else
        CategorieSentry = SENTRY_IGNORAT
    End If
End Function

' Categoria e in coada robotului (de procesat sau de luat cu Assign to me)?
Public Function CategorieInCoada(ByVal categorie As String) As Boolean
    CategorieInCoada = (categorie = SENTRY_DE_PROCESAT Or categorie = SENTRY_NEALOCAT Or categorie = SENTRY_NOU_AL_TAU)
End Function

' v3.81: tichetul trebuie luat intai cu Assign to me (nealocat)? Tichetele alocate altcuiva nu se ating niciodata.
Public Function CategorieCereAssign(ByVal categorie As String) As Boolean
    CategorieCereAssign = (categorie = SENTRY_NEALOCAT)
End Function

' Randurile din ScriptTicheteSentry (de la una sau mai multe liste, despartite prin TAB) -> unul pe rand (vbLf):
' "categorie|numar|sys_id|state|opened_at|sys_updated_on", fara dubluri (dupa numar). Intai coada (CategorieInCoada),
' cel mai vechi deschis primul; apoi restul, in ordinea primita. Randurile stricate se lasa deoparte.
Public Function ClasificaSentry(ByVal randuri As String) As String
    Dim p As Variant, f As Variant
    Dim coada() As String, chei() As String, rest As String, vazute As String, linie As String, cat As String, tmp As String
    Dim i As Long, j As Long, n As Long

    vazute = ","
    p = Split(Replace(randuri, vbLf, vbTab), vbTab)
    ReDim coada(0 To UBound(p) + 1)
    ReDim chei(0 To UBound(p) + 1)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||||||", "|")
        If EsteNumarTichet(CStr(f(0))) And EsteSysId(CStr(f(1))) Then
            If InStr(1, vazute, "," & UCase$(CStr(f(0))) & ",", vbBinaryCompare) = 0 Then
                vazute = vazute & UCase$(CStr(f(0))) & ","
                cat = CategorieSentry(CStr(f(2)), CStr(f(3)), CStr(f(4)))
                linie = cat & "|" & f(0) & "|" & f(1) & "|" & Trim$(CStr(f(2))) & "|" & f(5) & "|" & f(6)
                If CategorieInCoada(cat) Then
                    coada(n) = linie
                    chei(n) = CStr(f(5))
                    j = n
                    Do While j > 0
                        If chei(j - 1) <= chei(j) Then Exit Do
                        tmp = chei(j - 1): chei(j - 1) = chei(j): chei(j) = tmp
                        tmp = coada(j - 1): coada(j - 1) = coada(j): coada(j) = tmp
                        j = j - 1
                    Loop
                    n = n + 1
                Else
                    If Len(rest) > 0 Then rest = rest & vbLf
                    rest = rest & linie
                End If
            End If
        End If
    Next i
    For i = 0 To n - 1
        If Len(ClasificaSentry) > 0 Then ClasificaSentry = ClasificaSentry & vbLf
        ClasificaSentry = ClasificaSentry & coada(i)
    Next i
    If Len(rest) > 0 Then
        If Len(ClasificaSentry) > 0 Then ClasificaSentry = ClasificaSentry & vbLf
        ClasificaSentry = ClasificaSentry & rest
    End If
End Function

' Pe scurt, pentru Log si Panou: "12 tichete: 2 de procesat (AFC1, AFC2), 1 nealocat (AFC3), 3 ale colegilor, 6 in alta stare".
' Cel mult 5 numere pe categorie, apoi "+N".
Public Function RezumatSentry(ByVal clasificate As String) As String
    Dim cats As Variant
    Dim k As Long, total As Long, n As Long
    Dim s As String, nr As String

    If Len(clasificate) > 0 Then total = UBound(Split(clasificate, vbLf)) + 1
    s = total & IIf(total = 1, " tichet", " tichete")
    cats = Array(SENTRY_DE_PROCESAT, SENTRY_NEALOCAT, SENTRY_NOU_AL_TAU, SENTRY_REDESCHIS, SENTRY_ALTUL, SENTRY_IGNORAT)
    For k = LBound(cats) To UBound(cats)
        n = NumarCategorie(clasificate, CStr(cats(k)), nr)
        If n > 0 Then
            If InStr(s, ":") = 0 Then s = s & ": " Else s = s & ", "
            s = s & n & " " & EtichetaCategorieSentry(CStr(cats(k)), n > 1)
            If CStr(cats(k)) <> SENTRY_ALTUL And CStr(cats(k)) <> SENTRY_IGNORAT Then s = s & " (" & nr & ")"
        End If
    Next k
    RezumatSentry = s
End Function

' Cate tichete are categoria; nr = primele 5 numere, cu ", " (si "+N" daca sunt mai multe).
Private Function NumarCategorie(ByVal clasificate As String, ByVal categorie As String, ByRef nr As String) As Long
    Dim p As Variant
    Dim i As Long, n As Long

    nr = ""
    If Len(clasificate) = 0 Then Exit Function
    p = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        If Left$(CStr(p(i)), Len(categorie) + 1) = categorie & "|" Then
            n = n + 1
            If n <= 5 Then
                If Len(nr) > 0 Then nr = nr & ", "
                nr = nr & Split(CStr(p(i)), "|")(1)
            End If
        End If
    Next i
    If n > 5 Then nr = nr & " +" & (n - 5)
    NumarCategorie = n
End Function

' Ce inseamna categoria, pentru oameni (singular / plural).
Public Function EtichetaCategorieSentry(ByVal categorie As String, Optional ByVal plural As Boolean = False) As String
    Select Case categorie
        Case SENTRY_DE_PROCESAT: EtichetaCategorieSentry = "de procesat"
        Case SENTRY_NEALOCAT: EtichetaCategorieSentry = IIf(plural, "nealocate", "nealocat")
        Case SENTRY_NOU_AL_TAU: EtichetaCategorieSentry = IIf(plural, "New ale tale", "New al tau")
        Case SENTRY_REDESCHIS: EtichetaCategorieSentry = IIf(plural, "redeschise", "redeschis")
        Case SENTRY_ALTUL: EtichetaCategorieSentry = IIf(plural, "ale colegilor", "al unui coleg")
        Case Else: EtichetaCategorieSentry = "in alta stare"
    End Select
End Function

' Randurile din clasificate care nu erau la cautarea dinainte (acelasi numar in aceeasi categorie), doar coada si
' tichetele redeschise: Log-ul scrie doar ce s-a schimbat.
Public Function NoiSentry(ByVal clasificate As String, ByVal inainte As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim cheie As String, vechi As String

    If Len(clasificate) = 0 Then Exit Function
    vechi = vbLf & CheiSentry(inainte) & vbLf
    p = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        If CategorieInCoada(CStr(f(0))) Or CStr(f(0)) = SENTRY_REDESCHIS Then
            cheie = f(0) & "|" & UCase$(CStr(f(1)))
            If InStr(1, vechi, vbLf & cheie & vbLf, vbBinaryCompare) = 0 Then
                If Len(NoiSentry) > 0 Then NoiSentry = NoiSentry & vbLf
                NoiSentry = NoiSentry & p(i)
            End If
        End If
    Next i
End Function

' "categorie|NUMAR" pe randuri, din clasificate.
Private Function CheiSentry(ByVal clasificate As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long

    If Len(clasificate) = 0 Then Exit Function
    p = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        If Len(CheiSentry) > 0 Then CheiSentry = CheiSentry & vbLf
        CheiSentry = CheiSentry & f(0) & "|" & UCase$(CStr(f(1)))
    Next i
End Function

' ---------------------------------------------------------------------
'  v3.81: SENTRY MODE proceseaza. Tichetele deja incercate de Sentry
'  ("NUMAR=sys_updated_on" pe randuri; updated gol = inca necitit dupa
'  incercare), urmatorul tichet din coada, inactivitatea, anuntul si
'  Assign to me pe pagina tichetului.
' ---------------------------------------------------------------------
Public Function EsteSaritSentry(ByVal sarite As String, ByVal numar As String) As Boolean
    Dim nr As String

    nr = UCase$(Trim$(numar))
    If Len(nr) = 0 Then Exit Function
    EsteSaritSentry = (InStr(1, vbLf & UCase$(sarite), vbLf & nr & "=", vbBinaryCompare) > 0)
End Function

Public Function AdaugaSaritSentry(ByVal sarite As String, ByVal numar As String) As String
    Dim nr As String, r As String

    nr = UCase$(Trim$(numar))
    r = sarite
    If Len(nr) > 0 And Not EsteSaritSentry(sarite, nr) Then
        If Len(r) > 0 Then r = r & vbLf
        r = r & nr & "="
    End If
    AdaugaSaritSentry = r
End Function

' Dupa o cautare: updated-ul gol primeste valoarea de acum; un tichet schimbat de atunci (alt sys_updated_on, de ex. aprobat
' sau completat de solicitant) iese din lista si se reia. Un tichet care nu mai e in liste ramane in lista.
Public Function SariteDupaCautare(ByVal sarite As String, ByVal clasificate As String) As String
    Dim p As Variant, q As Variant, f As Variant
    Dim i As Long, j As Long
    Dim nr As String, upd As String, acum As String, linie As String, r As String
    Dim gasit As Boolean

    If Len(sarite) = 0 Then Exit Function
    p = Split(sarite, vbLf)
    q = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        nr = UCase$(Trim$(Split(CStr(p(i)) & "=", "=")(0)))
        upd = Mid$(CStr(p(i)), InStr(CStr(p(i)) & "=", "=") + 1)
        If Len(nr) > 0 Then
            acum = ""
            gasit = False
            For j = LBound(q) To UBound(q)
                f = Split(CStr(q(j)) & "|||||", "|")
                If UCase$(CStr(f(1))) = nr Then
                    acum = CStr(f(5))
                    gasit = True
                    Exit For
                End If
            Next j
            If Not gasit Or acum = upd Then
                linie = nr & "=" & upd
            ElseIf Len(upd) = 0 Then
                linie = nr & "=" & acum
            Else
                linie = ""
            End If
            If Len(linie) > 0 Then
                If Len(r) > 0 Then r = r & vbLf
                r = r & linie
            End If
        End If
    Next i
    SariteDupaCautare = r
End Function

' Numerele din inainte care nu mai sunt in dupa (tichetele reluate), cu ", ".
Public Function NumereScoaseSentry(ByVal inainte As String, ByVal dupa As String) As String
    Dim p As Variant
    Dim i As Long
    Dim nr As String, r As String

    If Len(inainte) = 0 Then Exit Function
    p = Split(inainte, vbLf)
    For i = LBound(p) To UBound(p)
        nr = UCase$(Trim$(Split(CStr(p(i)) & "=", "=")(0)))
        If Len(nr) > 0 And Not EsteSaritSentry(dupa, nr) Then
            If Len(r) > 0 Then r = r & ", "
            r = r & nr
        End If
    Next i
    NumereScoaseSentry = r
End Function

' Primul rand din coada (CategorieInCoada) care nu e printre tichetele deja incercate; "" = nimic de facut.
Public Function PrimulDinCoadaSentry(ByVal clasificate As String, ByVal sarite As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long

    If Len(clasificate) = 0 Then Exit Function
    p = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        If CategorieInCoada(CStr(f(0))) And Not EsteSaritSentry(sarite, CStr(f(1))) Then
            PrimulDinCoadaSentry = CStr(p(i))
            Exit Function
        End If
    Next i
End Function

' Secundele de la ultima atingere a mouse-ului sau a tastaturii (GetTickCount si LASTINPUTINFO.dwTime, ms, ca Long cu semn,
' care trec prin 0 la 2^32).
Public Function InactivSecunde(ByVal tickAcum As Double, ByVal tickUltim As Double) As Double
    Dim a As Double, b As Double, d As Double

    a = tickAcum
    b = tickUltim
    If a < 0 Then a = a + DOI_LA_32
    If b < 0 Then b = b + DOI_LA_32
    d = a - b
    If d < 0 Then d = d + DOI_LA_32
    InactivSecunde = d / 1000
End Function

' Textul ferestrei de dinaintea unui tichet (Da = incep acum, Nu = aman; fara niciun clic = incep).
Public Function TextAnuntSentry(ByVal numar As String, ByVal categorie As String, ByVal secunde As Long, _
                                ByVal minuteAmanare As Long) As String
    TextAnuntSentry = "SENTRY MODE: incep tichetul " & numar & " (" & EtichetaCategorieSentry(categorie) & ") in " & secunde & " s." & _
        IIf(CategorieCereAssign(categorie), vbCrLf & "Intai il iau cu Assign to me (devine al tau).", "") & vbCrLf & vbCrLf & _
        "Robotul ia tastatura si lucreaza in SAP: nu folosi mouse-ul si tastatura pana termina." & vbCrLf & vbCrLf & _
        "Da = incep acum. Nu = aman " & minuteAmanare & " minute. Niciun clic = incep."
End Function

' Pe pagina tichetului (Tichete.ArataTichet) apasa butonul vizibil "Assign to me", doar daca pagina arata numarul tichetului
' (ca la Propose Solution: butonul unui tab ascuns, cu alt tichet, nu se atinge). Asteapta cel mult 30 s sa apara.
' -> "OK<TAB>Assign to me apasat", "NUGASIT<TAB>ce lipseste" sau "EROARE<TAB>0<TAB>mesaj".
Public Function ScriptAssignToMe(ByVal numar As String) As String
    If Not EsteNumarTichet(numar) Then Exit Function
    ScriptAssignToMe = CALLBACK & "var N=" & JsonText(numar) & ";" & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return e.getClientRects&&e.getClientRects().length>0;}" & _
        "function txt(e){return ((e.getAttribute&&e.getAttribute('aria-label'))||e.textContent||'').replace(/\s+/g,' ').trim();}" & _
        "function buton(r,t){var L=toate(r);for(var i=0;i<L.length;i++){var e=L[i];" & _
        "if((e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button'))&&txt(e)===t&&viz(e)&&!e.disabled)return e;}return null;}" & _
        "function arata(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!viz(e))continue;" & _
        "if((e.tagName==='INPUT'&&e.value===N)||(e.childElementCount===0&&(e.textContent||'').trim()===N))return true;}return false;}" & _
        "var t0=Date.now();function bucla(){try{var b=buton(document,'Assign to me');" & _
        "if(b&&arata()){b.click();cb('OK\tAssign to me apasat');return;}" & _
        "if(Date.now()-t0>30000){cb('NUGASIT\t'+(b?'numarul tichetului '+N+' pe pagina (alt tichet deschis?)':'butonul Assign to me'));return;}" & _
        "}catch(e){cb('EROARE\t0\t'+e);return;}setTimeout(bucla,500);}bucla();"
End Function

' v3.82: inainte de un tichet (Tichete.ArataTichet), inchide taburile de tichete din Workspace (butoanele vizibile
' "Close Tab <nume>"), ca sa nu se adune peste limita ServiceNow. Daca dupa un clic apare o fereastra (de ex. modificari
' nesalvate), apasa doar Cancel in ea, lasa tabul deschis si se opreste; daca pe pagina e deja o fereastra, nu inchide
' nimic. Fara cereri catre server. -> "OK<TAB>cate am inchis<TAB>numele lor (cu , )<TAB>ce am lasat deschis".
Public Function ScriptInchideTaburi() As String
    ScriptInchideTaburi = CALLBACK & _
        "function toate(r,a){a=a||[];if(r.shadowRoot)toate(r.shadowRoot,a);var L=r.querySelectorAll?r.querySelectorAll('*'):[];" & _
        "for(var i=0;i<L.length;i++){a.push(L[i]);if(L[i].shadowRoot)toate(L[i].shadowRoot,a);}return a;}" & _
        "function viz(e){return e.getClientRects&&e.getClientRects().length>0;}" & _
        "function txt(e){return ((e.getAttribute&&e.getAttribute('aria-label'))||e.textContent||'').replace(/\s+/g,' ').trim();}" & _
        "function eb(e){return (e.tagName==='BUTTON'||(e.getAttribute&&e.getAttribute('role')==='button'))&&viz(e)&&!e.disabled;}" & _
        "function buton(r,t){var L=toate(r);for(var i=0;i<L.length;i++){if(eb(L[i])&&txt(L[i])===t)return L[i];}return null;}" & _
        "function dlg(){var L=toate(document);for(var i=L.length-1;i>=0;i--){var e=L[i],tn=e.tagName||'';" & _
        "if(((e.getAttribute&&e.getAttribute('role')==='dialog')||tn.indexOf('MODAL')>=0)&&viz(e))return e;}return null;}" & _
        "var inch=[],lasat=[],sar={},ultim='',rep=0,k=0;" & _
        "function urm(){var L=toate(document);for(var i=0;i<L.length;i++){var e=L[i];if(!eb(e))continue;" & _
        "var m=/^Close Tab (.+)$/.exec(txt(e));if(m&&!sar[m[1]])return {b:e,n:m[1]};}return null;}" & _
        "function gata(){setTimeout(function(){cb('OK\t'+inch.length+'\t'+inch.join(', ')+'\t'+lasat.join(', '));},800);}" & _
        "function pas(){try{" & _
        "if(k===0&&dlg()){cb('OK\t0\t\tfereastra deschisa pe pagina: nu inchid taburi');return;}" & _
        "if(k>0){var d=dlg();if(d){var c=buton(d,'Cancel');if(c)c.click();inch.pop();lasat.push(ultim+(c?'':' (fereastra fara Cancel)'));gata();return;}}" & _
        "var u=urm();if(!u||k>=40){gata();return;}" & _
        "if(u.n===ultim){if(rep<5){rep++;setTimeout(pas,400);return;}sar[ultim]=1;inch.pop();lasat.push(ultim+' (nu s-a inchis)');rep=0;setTimeout(pas,0);return;}" & _
        "rep=0;ultim=u.n;u.b.click();inch.push(u.n);k++;setTimeout(pas,400);" & _
        "}catch(e){cb('EROARE\t0\t'+e);}}pas();"
End Function

' v3.81: listele pe care le urmaresti (comutatorul din meniul butonului SENTRY MODE). oprite = numerele listelor din
' SentryListe oprite de tine (Config SentryListeOprite, de ex. "2" sau "1, 3"). Lista nr (de la 1) e pornita?
Public Function ListaSentryActiva(ByVal oprite As String, ByVal nr As Long) As Boolean
    ListaSentryActiva = (InStr(1, "," & NumereListe(oprite) & ",", "," & nr & ",", vbBinaryCompare) = 0)
End Function

' Porneste / opreste lista nr. -> noua valoare pentru SentryListeOprite (numere crescatoare, cu ", ").
Public Function ComutaListaSentry(ByVal oprite As String, ByVal nr As Long) As String
    Dim s As String

    s = NumereListe(oprite)
    If ListaSentryActiva(s, nr) Then
        s = NumereListe(s & "," & nr)
    Else
        s = NumereListe(Replace("," & s & ",", "," & nr & ",", ","))
    End If
    ComutaListaSentry = Replace(s, ",", ", ")
End Function

' Numerele din text (1-99), fara dubluri, crescatoare, cu "," ("2, 1;x 3" -> "1,2,3").
Private Function NumereListe(ByVal s As String) As String
    Dim ok(1 To 99) As Boolean
    Dim i As Long, n As Long
    Dim c As String, cur As String, r As String

    For i = 1 To Len(s) + 1
        c = Mid$(s, i, 1)
        If Len(c) = 1 And c Like "[0-9]" Then
            cur = cur & c
        Else
            If Len(cur) > 0 And Len(cur) <= 2 Then
                n = CLng(cur)
                If n >= 1 Then ok(n) = True
            End If
            cur = ""
        End If
    Next i
    For n = 1 To 99
        If ok(n) Then
            If Len(r) > 0 Then r = r & ","
            r = r & n
        End If
    Next n
    NumereListe = r
End Function

' =====================================================================
'  v4.04: pregatirea din timp (SENTRY MODE, doar citire)
' =====================================================================
' Config SentryPregatite: cate tichete din coada pregateste Sentry din timp (0 = deloc; cel mult PREGATITE_MAX).
Public Function NrPregatiteSentry(ByVal text As String) As Long
    Dim t As String
    Dim n As Double

    t = Trim$(text)
    If Len(t) = 0 Or Not IsNumeric(t) Then
        NrPregatiteSentry = PREGATITE_MAX
        Exit Function
    End If
    n = Val(Replace(t, ",", "."))
    If n < 0 Then n = 0
    If n > PREGATITE_MAX Then n = PREGATITE_MAX
    NrPregatiteSentry = CLng(Int(n))
End Function

' Primul dintre primele "maxim" tichete din coada (ordinea lui PrimulDinCoadaSentry) care nu e inca pregatit
' pentru sys_updated_on-ul lui de acum. Randul din clasificate, "" = nimic de pregatit.
Public Function DePregatitSentry(ByVal clasificate As String, ByVal sarite As String, ByVal pregatite As String, _
                                 ByVal maxim As Long) As String
    Dim p As Variant, f As Variant
    Dim i As Long, k As Long

    If Len(clasificate) = 0 Or maxim <= 0 Then Exit Function
    p = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "|||||", "|")
        If CategorieInCoada(CStr(f(0))) And Not EsteSaritSentry(sarite, CStr(f(1))) Then
            k = k + 1
            If k > maxim Then Exit Function
            If Len(RandPregatire(pregatite, CStr(f(1)), CStr(f(5)))) = 0 Then
                DePregatitSentry = CStr(p(i))
                Exit Function
            End If
        End If
    Next i
End Function

' "sys_updated_on|stare|atasament|text" al tichetului pregatit ("" = nepregatit).
Public Function PregatireSentry(ByVal pregatite As String, ByVal numar As String) As String
    Dim r As String
    Dim f As Variant

    r = RandPregatire(pregatite, numar, Chr$(0))
    If Len(r) = 0 Then Exit Function
    f = Split(r & "||||", "|")
    PregatireSentry = f(1) & "|" & f(2) & "|" & f(3) & "|" & f(4)
End Function

' Problema gasita la pregatirea acestui rand din coada ("categorie|numar|sys_id|state|opened_at|sys_updated_on"), cu
' acelasi sys_updated_on; "" = nicio problema (sau nepregatit, ori schimbat de atunci).
Public Function ProblemaPregatireSentry(ByVal pregatite As String, ByVal linieCoada As String) As String
    Dim f As Variant, g As Variant
    Dim r As String

    f = Split(linieCoada & "|||||", "|")
    r = RandPregatire(pregatite, CStr(f(1)), CStr(f(5)))
    If Len(r) = 0 Then Exit Function
    g = Split(r & "||||", "|")
    If CStr(g(2)) <> PREG_PROBLEMA Then Exit Function
    If Len(CStr(g(4))) > 0 Then
        ProblemaPregatireSentry = CStr(g(4))
    Else
        ProblemaPregatireSentry = "problema la pregatirea din timp"
    End If
End Function

' Pentru Log si meniu.
Public Function EtichetaPregatireSentry(ByVal stare As String) As String
    Select Case stare
        Case PREG_GATA
            EtichetaPregatireSentry = "gata"
        Case PREG_PROBLEMA
            EtichetaPregatireSentry = "PROBLEMA"
        Case PREG_OCR
            EtichetaPregatireSentry = "PDF scanat, OCR in fundal"
        Case PREG_EROARE
            EtichetaPregatireSentry = "necitit (il face robotul ca de obicei)"
        Case Else
            EtichetaPregatireSentry = stare
    End Select
End Function

' Un rand pe tichet: "AFC1: gata - JosefE_EP1 -> EP1" ("" = niciunul).
Public Function DetaliiPregatiteSentry(ByVal pregatite As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim r As String

    If Len(pregatite) = 0 Then Exit Function
    p = Split(pregatite, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||||", "|")
        If Len(CStr(f(0))) > 0 Then
            r = r & IIf(Len(r) > 0, vbLf, "") & CStr(f(0)) & ": " & EtichetaPregatireSentry(CStr(f(2))) & _
                IIf(Len(CStr(f(4))) > 0, " - " & CStr(f(4)), "")
        End If
    Next i
    DetaliiPregatiteSentry = r
End Function

' Pregatirea tichetului, pusa (sau inlocuita) in lista.
Public Function PunePregatireSentry(ByVal pregatite As String, ByVal numar As String, ByVal actualizat As String, _
                                    ByVal stare As String, ByVal atasament As String, ByVal text As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim r As String, nr As String

    nr = UCase$(Trim$(numar))
    If Len(nr) = 0 Then
        PunePregatireSentry = pregatite
        Exit Function
    End If
    If Len(pregatite) > 0 Then
        p = Split(pregatite, vbLf)
        For i = LBound(p) To UBound(p)
            f = Split(CStr(p(i)) & "|", "|")
            If Len(CStr(p(i))) > 0 And UCase$(CStr(f(0))) <> nr Then r = r & IIf(Len(r) > 0, vbLf, "") & CStr(p(i))
        Next i
    End If
    r = r & IIf(Len(r) > 0, vbLf, "") & nr & "|" & CurataCamp(actualizat) & "|" & CurataCamp(stare) & "|" & _
        CurataCamp(atasament) & "|" & Left$(CurataCamp(text), 300)
    PunePregatireSentry = r
End Function

' Pastreaza doar tichetele inca in liste cu acelasi sys_updated_on (altfel s-au schimbat si se pregatesc din nou).
Public Function CuratePregatiteSentry(ByVal pregatite As String, ByVal clasificate As String) As String
    Dim p As Variant, f As Variant, c As Variant, g As Variant
    Dim i As Long, j As Long
    Dim r As String
    Dim pastrez As Boolean

    If Len(pregatite) = 0 Then Exit Function
    p = Split(pregatite, vbLf)
    c = Split(clasificate, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        pastrez = False
        If Len(clasificate) > 0 Then
            For j = LBound(c) To UBound(c)
                g = Split(CStr(c(j)) & "|||||", "|")
                If UCase$(CStr(g(1))) = UCase$(CStr(f(0))) And CStr(g(5)) = CStr(f(1)) Then pastrez = True
            Next j
        End If
        If pastrez And Len(CStr(f(0))) > 0 Then r = r & IIf(Len(r) > 0, vbLf, "") & CStr(p(i))
    Next i
    CuratePregatiteSentry = r
End Function

' Numerele din "inainte" care nu mai sunt in "dupa" (pentru dosarele lor de pregatire), despartite prin vbLf.
Public Function ScoasePregatiteSentry(ByVal inainte As String, ByVal dupa As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim r As String

    If Len(inainte) = 0 Then Exit Function
    p = Split(inainte, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "|", "|")
        If Len(CStr(f(0))) > 0 Then
            If Len(RandPregatire(dupa, CStr(f(0)), Chr$(0))) = 0 Then r = r & IIf(Len(r) > 0, vbLf, "") & CStr(f(0))
        End If
    Next i
    ScoasePregatiteSentry = r
End Function

' Numerele cu o anumita stare (de ex. PREG_OCR), despartite prin vbLf.
Public Function PregatiteCuStarea(ByVal pregatite As String, ByVal stare As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim r As String

    If Len(pregatite) = 0 Then Exit Function
    p = Split(pregatite, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "|||", "|")
        If CStr(f(2)) = stare And Len(CStr(f(0))) > 0 Then r = r & IIf(Len(r) > 0, vbLf, "") & CStr(f(0))
    Next i
    PregatiteCuStarea = r
End Function

' Pentru meniu / Log: "pregatite din timp: 2 gata, 1 cu problema (AFC3), 1 OCR in lucru" ("" = niciunul).
Public Function RezumatPregatiteSentry(ByVal pregatite As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long, nGata As Long, nProb As Long, nOcr As Long, nErr As Long
    Dim prob As String, s As String

    If Len(pregatite) = 0 Then Exit Function
    p = Split(pregatite, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "|||", "|")
        Select Case CStr(f(2))
            Case PREG_GATA
                nGata = nGata + 1
            Case PREG_PROBLEMA
                nProb = nProb + 1
                prob = prob & IIf(Len(prob) > 0, ", ", "") & CStr(f(0))
            Case PREG_OCR
                nOcr = nOcr + 1
            Case PREG_EROARE
                nErr = nErr + 1
        End Select
    Next i
    If nGata > 0 Then s = nGata & " gata"
    If nProb > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & nProb & " cu problema (" & prob & ")"
    If nOcr > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & nOcr & " OCR in lucru"
    If nErr > 0 Then s = s & IIf(Len(s) > 0, ", ", "") & nErr & " necitite"
    If Len(s) > 0 Then RezumatPregatiteSentry = "pregatite din timp: " & s
End Function

' Randul pregatirii unui tichet ("" = nu e). actualizat = Chr$(0): oricare.
Private Function RandPregatire(ByVal pregatite As String, ByVal numar As String, ByVal actualizat As String) As String
    Dim p As Variant, f As Variant
    Dim i As Long
    Dim nr As String

    nr = UCase$(Trim$(numar))
    If Len(pregatite) = 0 Or Len(nr) = 0 Then Exit Function
    p = Split(pregatite, vbLf)
    For i = LBound(p) To UBound(p)
        f = Split(CStr(p(i)) & "||", "|")
        If UCase$(CStr(f(0))) = nr Then
            If actualizat = Chr$(0) Or CStr(f(1)) = actualizat Then RandPregatire = CStr(p(i))
            Exit Function
        End If
    Next i
End Function

Private Function CurataCamp(ByVal s As String) As String
    CurataCamp = Trim$(Replace(Replace(Replace(Replace(s, "|", "/"), vbCr, " "), vbLf, " "), vbTab, " "))
End Function
