Attribute VB_Name = "PanouAranjare"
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
'  PanouAranjare - calculul aranjarii Panoului "Pupitru" (v3.42), fara
'  obiecte Excel, ca sa se poata testa in LibreOffice
'  (tools/test_panou_aranjare.py). Primeste marimea zonei vizibile a foii
'  (puncte, zoom 100%) si starea Panoului; intoarce treapta (XS / S / SL /
'  M / L) si dreptunghiul fiecarei forme: "nume|x|y|w|h|pt10" pe randuri,
'  geometria in puncte intregi, marimea textului in zecimi de punct.
'  Regulile: docs/superpowers/specs/2026-11-19-panou-pupitru-design.md,
'  sectiunile 6.1-6.3. Pupitru.bas deseneaza formele dupa rezultat.
' =====================================================================

' Pragurile treptelor (spec 6.1), in puncte; se calibreaza cu proba v3.41.
Private Const PRAG_XS_H As Long = 200
Private Const PRAG_S_H As Long = 360
Private Const PRAG_S_W As Long = 440
Private Const PRAG_SL_W As Long = 620
Private Const PRAG_M_W As Long = 820
Private Const PRAG_CFG_INTREG As Long = 640
Private Const PRAG_CFG_DOUA_H As Long = 480
Private Const PRAG_CFG_DOUA_W As Long = 520
Private Const PRAG_RECENT_M As Long = 760
Private Const PRAG_SL_NORM As Long = 240
Private Const PRAG_SL_ETICHETE As Long = 300
Private Const PRAG_S_COLOANA As Long = 480
Private Const PRAG_ETICHETE_W As Long = 520

' Masurile (spec 6.3), in puncte.
Private Const SP As Long = 8
Private Const CPX As Long = 11
Private Const CPY As Long = 9
Private Const H_BARA As Long = 28
Private Const H_BARA_S As Long = 22
Private Const H_LINIE_REAL As Long = 3
Private Const H_BTN As Long = 34
Private Const H_BTN2 As Long = 24
Private Const H_RAND As Long = 24
Private Const H_RAND_C As Long = 18
Private Const H_SEG As Long = 18
Private Const H_SEG_C As Long = 16
Private Const H_CHIP As Long = 16
Private Const H_CHIP_C As Long = 14
Private Const H_PISTA As Long = 6
Private Const LAT_ET As Long = 58
Private Const LAT_ICON As Long = 24
Private Const MAX_SIST As Long = 8
Private Const MAX_BLK As Long = 10
Private Const TEXT_COPYRIGHT As String = "(c) 2026 Iulian Petcu"

Private mRez As String
Private mPlas As Boolean
Private mW As Long
Private mH As Long
Private mMinStare As Long
Private mStare As String
Private mReal As Boolean
Private mFis As Boolean
Private mDeschis As Boolean
Private mAtentie As Boolean
Private mSablon As Boolean
Private mRecent As Long
Private mContinua As Long
Private mLista As Long              ' v3.77: tichete ramase dupa oprirea unei liste (butonul Continua lista)
Private mSistem As String
Private mTichet As String           ' tichetul ales (v3.46); "" = primul Open
Private mSist(1 To 8) As String
Private mNSist As Long
Private mBlk(1 To 10) As String
Private mNBlk As Long
Private mSeg(1 To 10) As String
Private mNSeg As Long
Private mTaiate As Long             ' elemente taiate / scoase de marginea zonei la ultima Aranjeaza (0 = incape)

' Fluxul (elemente puse pe randuri care se rup): pozitia curenta.
Private mFx0 As Long
Private mFx As Long
Private mFy0 As Long
Private mFy As Long
Private mFw As Long
Private mFlh As Long

' =====================================================================
'  Treapta si aranjarea
' =====================================================================
Public Function Treapta(ByVal latPt As Long, ByVal inaltPt As Long) As String
    If inaltPt < PRAG_XS_H Then
        Treapta = "XS"
    ElseIf inaltPt < PRAG_S_H Or latPt < PRAG_S_W Then
        If latPt >= PRAG_SL_W Then
            Treapta = "SL"
        Else
            Treapta = "S"
        End If
    ElseIf latPt < PRAG_M_W Then
        Treapta = "M"
    Else
        Treapta = "L"
    End If
End Function

Public Function Aranjeaza(ByVal latPt As Long, ByVal inaltPt As Long, ByVal optiuni As String) As String
    Dim t As String

    mW = latPt
    mH = inaltPt
    mRez = ""
    mTaiate = 0
    CitesteOptiuni optiuni
    t = Treapta(latPt, inaltPt)
    Select Case t
        Case "XS"
            mMinStare = 120
            mPlas = True
            PuneXS
        Case "SL"
            mMinStare = 130
            AranjeazaSL
        Case "S"
            mMinStare = 130
            If inaltPt >= PRAG_S_COLOANA Then
                AranjeazaColoana False, False
            Else
                AranjeazaS
            End If
        Case "M"
            mMinStare = 150
            AranjeazaColoana False, (latPt >= PRAG_ETICHETE_W)
        Case Else
            mMinStare = 190
            AranjeazaL
    End Select
    If Len(mRez) > 0 Then mRez = Left$(mRez, Len(mRez) - 1)
    Aranjeaza = mRez
End Function

' Cate elemente a trebuit sa taie sau sa scoata ultima Aranjeaza ca sa ramana in zona (testul cere 0).
Public Function Taiate() As Long
    Taiate = mTaiate
End Function

' Toate numele de forme pe care le poate intoarce Aranjeaza (Pupitru le creeaza pe toate).
Public Function NumeElemente() As String
    Dim s As String, i As Long

    s = "pp_bara,pp_linie_real,pp_titlu,pp_versiune,pp_sistem,pp_mod,pp_tab_config,pp_tab_pasi,pp_tab_log," & _
        "pp_tab_rezultate,pp_foi,pp_concentrare,pp_unelte," & _
        "pp_stare_card,pp_stare_punct,pp_stare_cuvant,pp_stare_timp,pp_stare_detaliu"
    For i = 1 To MAX_BLK
        s = s & ",pp_seg_" & i & ",pp_seg_et_" & i
    Next i
    s = s & ",pp_pas,pp_bloc,pp_cifre_titlu,pp_comenzi_et,pp_comenzi,pp_facturi_et,pp_facturi,pp_tichet_et,pp_tichet," & _
        "pp_cifre_linie,pp_atentie," & _
        "pp_continua,pp_continua_alt,pp_continua_lista,pp_porneste,pp_opreste,pp_sentry,pp_avert_real,pp_nota,pp_moduri," & _
        "pp_cfg_card,pp_cfg_titlu,pp_cfg_blocata,pp_cfg_restrange,pp_inapoi,pp_cfg_et_sistem,pp_cfg_et_sursa," & _
        "pp_cfg_et_fisier,pp_cfg_et_mod,pp_cfg_et_oprire,pp_cfg_et_blocuri"
    For i = 1 To MAX_SIST
        s = s & ",pp_sys_" & i
    Next i
    s = s & ",pp_sys_nota,pp_sys_nou,pp_sursa_tichete,pp_sursa_fisiere,pp_tic_primul,pp_tic_toate,pp_tic_ales,pp_fis_nota,pp_fis_auto,pp_fis_manual," & _
        "pp_fis_alege,pp_fis_nume,pp_fis_detalii,pp_fis_stare,pp_fis_reimprospateaza,pp_fis_downloads,pp_fis_sablon," & _
        "pp_mod_test,pp_mod_real,pp_oprire"
    For i = 1 To MAX_BLK
        s = s & ",pp_blk_" & i
    Next i
    s = s & ",pp_blk_nota,pp_rezumat,pp_rezumat_text,pp_modifica,pp_recent_card,pp_recent_titlu"
    For i = 1 To 5
        s = s & ",pp_recent_col_" & i
    Next i
    s = s & ",pp_copyright,pp_banda"
    NumeElemente = Replace(s, ",", vbLf)
End Function

' Valoarea unei chei din "cheie=valoare;cheie=valoare".
Public Function Optiune(ByVal optiuni As String, ByVal cheie As String, ByVal implicit As String) As String
    Dim p As Variant, i As Long, k As Long, s As String

    Optiune = implicit
    If Len(optiuni) = 0 Then Exit Function
    p = Split(optiuni, ";")
    For i = LBound(p) To UBound(p)
        s = CStr(p(i))
        k = InStr(s, "=")
        If k > 1 Then
            If LCase$(Trim$(Left$(s, k - 1))) = LCase$(cheie) Then
                Optiune = Mid$(s, k + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' =====================================================================
'  Functiile mici (folosite si de Pupitru.Reda)
' =====================================================================

' Latimea estimata a unui text in Segoe UI (puncte), pe clase de caractere.
Public Function LatimeText(ByVal text As String, ByVal pt10 As Long, ByVal bold As Boolean) As Long
    Dim i As Long, c As String, u As Long, s As Double

    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        c = Mid$(text, i, 1)
        u = AscW(c)
        If u > 127 Or u < 0 Then
            s = s + 80
        ElseIf c = " " Then
            s = s + 28
        ElseIf InStr("iljtfI.,:;'!|()[]", c) > 0 Then
            s = s + 30
        ElseIf InStr("mwMW", c) > 0 Then
            s = s + 85
        ElseIf c >= "0" And c <= "9" Then
            s = s + 56
        ElseIf c >= "A" And c <= "Z" Then
            s = s + 66
        Else
            s = s + 52
        End If
    Next i
    s = s * pt10 / 1000
    If bold Then s = s * 1.07
    LatimeText = Int(s) + 1
End Function

' Taie textul si pune "..." doar daca nu incape in latPt.
Public Function Scurteaza(ByVal text As String, ByVal latPt As Long, ByVal pt10 As Long, ByVal bold As Boolean) As String
    Dim n As Long

    ' formele au un singur rand: un mesaj pe mai multe randuri (de ex. o eroare) devine un rand
    text = Replace(Replace(Replace(Replace(text, vbCrLf, " "), vbCr, " "), vbLf, " "), vbTab, " ")
    If LatimeText(text, pt10, bold) <= latPt Then
        Scurteaza = text
        Exit Function
    End If
    For n = Len(text) - 1 To 0 Step -1
        If LatimeText(Left$(text, n) & "...", pt10, bold) <= latPt Then
            Scurteaza = RTrim$(Left$(text, n)) & "..."
            Exit Function
        End If
    Next n
    Scurteaza = ""
End Function

' Eticheta scurta a unui bloc, sub segmentul barei (cel mult 9 caractere).
Public Function EtichetaScurta(ByVal bloc As String) As String
    Dim t As String, k As Long

    t = Trim$(bloc)
    Select Case LCase$(t)
        Case "incarcare fisier"
            EtichetaScurta = "Incarcare"
        Case "creare comenzi"
            EtichetaScurta = "Comenzi"
        Case "export comenzi"
            EtichetaScurta = "Export"
        Case "facturare vf04"
            EtichetaScurta = "VF04"
        Case "export facturi v.21"
            EtichetaScurta = "V.21"
        Case "tichet inchidere"
            EtichetaScurta = "Inchidere"
        Case Else
            k = InStr(t, " ")
            If k > 3 Then t = Left$(t, k - 1)
            EtichetaScurta = Left$(t, 9)
    End Select
End Function

' Primul "v<cifre>.<cifre>" din numele fisierului ("Robot SAP v3.42.xlsm" -> "v3.42"), altfel "".
Public Function VersiuneDinNume(ByVal numeFisier As String) As String
    Dim i As Long, a As String, b As String

    For i = 1 To Len(numeFisier) - 1
        If LCase$(Mid$(numeFisier, i, 1)) = "v" Then
            a = Cifre(numeFisier, i + 1)
            If Len(a) > 0 Then
                If Mid$(numeFisier, i + 1 + Len(a), 1) = "." Then
                    b = Cifre(numeFisier, i + 2 + Len(a))
                    If Len(b) > 0 Then
                        VersiuneDinNume = "v" & a & "." & b
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Function Cifre(ByVal s As String, ByVal de As Long) As String
    Dim j As Long, c As String

    For j = de To Len(s)
        c = Mid$(s, j, 1)
        If c < "0" Or c > "9" Then Exit For
        Cifre = Cifre & c
    Next j
End Function

' Segmentele barei de progres: blocul fiecarui pas de rulat (unite cu vbLf) -> numele segmentelor unite cu ",";
' pasii consecutivi din acelasi bloc fac un segment; peste 10 segmente, al 10-lea devine "+N".
Public Function ListaBlocuri(ByVal blocuriPePasi As String) As String
    Dim p As Variant, i As Long, n As Long, prev As String, rez As String, al10 As String

    p = PasiNormalizati(blocuriPePasi)
    If IsEmpty(p) Then Exit Function
    For i = LBound(p) To UBound(p)
        If i = LBound(p) Or CStr(p(i)) <> prev Then
            n = n + 1
            prev = CStr(p(i))
            If n < MAX_BLK Then
                If n > 1 Then rez = rez & ","
                rez = rez & prev
            ElseIf n = MAX_BLK Then
                al10 = prev
            End If
        End If
    Next i
    If n = MAX_BLK Then
        rez = rez & "," & al10
    ElseIf n > MAX_BLK Then
        rez = rez & ",+" & (n - MAX_BLK + 1)
    End If
    ListaBlocuri = rez
End Function

' Pentru al k-lea pas de rulat: "segment,pasInSegment,pasiInSegment" (1-based; "0,0,0" pentru k = 0).
Public Function PozitieInBlocuri(ByVal blocuriPePasi As String, ByVal k As Long) As String
    Dim p As Variant, total As Long, i As Long, n As Long, nTot As Long, prev As String
    Dim segPas() As Long, s As Long, inceput As Long, marime As Long

    PozitieInBlocuri = "0,0,0"
    If k <= 0 Then Exit Function
    p = PasiNormalizati(blocuriPePasi)
    If IsEmpty(p) Then Exit Function
    total = UBound(p) - LBound(p) + 1
    If k > total Then k = total
    ReDim segPas(1 To total)
    For i = 1 To total
        If i = 1 Or CStr(p(LBound(p) + i - 1)) <> prev Then
            nTot = nTot + 1
            prev = CStr(p(LBound(p) + i - 1))
        End If
        segPas(i) = nTot
    Next i
    If nTot > MAX_BLK Then
        For i = 1 To total
            If segPas(i) > MAX_BLK Then segPas(i) = MAX_BLK
        Next i
    End If
    s = segPas(k)
    inceput = 0
    For i = 1 To total
        If segPas(i) = s Then
            If inceput = 0 Then inceput = i
            marime = marime + 1
        End If
    Next i
    n = k - inceput + 1
    PozitieInBlocuri = s & "," & n & "," & marime
End Function

' Blocul gol continua blocul de dinainte ("Pasi" daca nu e niciunul). Empty pentru lista goala.
Private Function PasiNormalizati(ByVal blocuriPePasi As String) As Variant
    Dim p As Variant, i As Long, prev As String, t As String

    If Len(blocuriPePasi) = 0 Then
        PasiNormalizati = Empty
        Exit Function
    End If
    p = Split(blocuriPePasi, vbLf)
    For i = LBound(p) To UBound(p)
        t = Trim$(Replace(CStr(p(i)), vbCr, ""))
        If Len(t) = 0 Then
            If Len(prev) = 0 Then
                t = "Pasi"
            Else
                t = prev
            End If
        End If
        p(i) = t
        prev = t
    Next i
    PasiNormalizati = p
End Function

' Umplerea fiecarui segment, in procente unite cu ",".
Public Function UmplereBlocuri(ByVal nSegmente As Long, ByVal segment As Long, ByVal pasIn As Long, _
                               ByVal pasiIn As Long, ByVal stare As String) As String
    Dim i As Long, v As Long, rez As String

    For i = 1 To nSegmente
        Select Case LCase$(stare)
            Case "gata"
                v = 100
            Case "pregatit"
                v = 0
            Case Else
                If i < segment Then
                    v = 100
                ElseIf i = segment Then
                    If LCase$(stare) = "oprit" Then
                        v = 100
                    ElseIf pasiIn > 0 Then
                        v = pasIn * 100 \ pasiIn
                    Else
                        v = 0
                    End If
                Else
                    v = 0
                End If
        End Select
        If i > 1 Then rez = rez & ","
        rez = rez & v
    Next i
    UmplereBlocuri = rez
End Function

' Textul alegerii "Ales" din randul Tichet: cu numarul, sau fara cand nu e ales niciunul.
Public Function TextTichetAles(ByVal tichet As String) As String
    If Len(tichet) > 0 Then
        TextTichetAles = "Ales: " & tichet & " " & ChrW(9998)
    Else
        TextTichetAles = "Ales... " & ChrW(9998)
    End If
End Function

' Randul de rezumat al configurarii (cand nu e loc pentru configurarea intreaga).
Public Function RezumatConfig(ByVal sistem As String, ByVal sursa As String, ByVal modReal As Boolean, _
                              ByVal blocuriActive As Long, ByVal blocuriTotal As Long, _
                              Optional ByVal tichet As String = "", Optional ByVal toateOpen As Boolean = False) As String
    Dim d As String, s As String

    d = " " & ChrW(183) & " "
    s = sistem & d
    If LCase$(sursa) = "fisiere" Then
        s = s & "Fisiere"
    ElseIf Len(tichet) > 0 Then
        s = s & "Tichet " & tichet
    ElseIf toateOpen Then
        s = s & "Toate Open"
    Else
        s = s & "Tichete"
    End If
    If modReal Then
        s = s & d & "Real"
    Else
        s = s & d & "Test"
    End If
    If blocuriTotal > 0 Then
        s = s & d & blocuriActive & "/" & blocuriTotal & " blocuri"
    Else
        s = s & d & "toti pasii"
    End If
    RezumatConfig = s
End Function

Public Function TimpScurs(ByVal secunde As Long) As String
    Dim h As Long, m As Long, s As Long

    If secunde < 0 Then secunde = 0
    h = secunde \ 3600
    m = (secunde Mod 3600) \ 60
    s = secunde Mod 60
    If h > 0 Then
        TimpScurs = h & ":" & Format$(m, "00") & ":" & Format$(s, "00")
    Else
        TimpScurs = Format$(m, "00") & ":" & Format$(s, "00")
    End If
End Function

' Cuvantul de stare (spec 6.2).
Public Function TextStare(ByVal stare As String, ByVal pas As Long) As String
    Select Case LCase$(stare)
        Case "ruleaza"
            TextStare = "Ruleaza"
        Case "oprit"
            If pas > 0 Then
                TextStare = "Oprit la pasul " & pas
            Else
                TextStare = "Oprit"
            End If
        Case "stoptest"
            TextStare = "Test oprit"
        Case "gata"
            TextStare = "Gata"
        Case Else
            TextStare = "Pregatit"
    End Select
End Function

' =====================================================================
'  Interne: optiunile
' =====================================================================
Private Sub CitesteOptiuni(ByVal o As String)
    mStare = LCase$(Optiune(o, "stare", "pregatit"))
    mReal = (LCase$(Optiune(o, "mod", "test")) = "real")
    mFis = (LCase$(Optiune(o, "sursa", "tichete")) = "fisiere")
    mDeschis = (LCase$(Optiune(o, "cfg", "strans")) = "deschis")
    mAtentie = (Optiune(o, "atentie", "0") = "1")
    mSablon = (Optiune(o, "sablon", "0") = "1")
    mRecent = CLng(Val(Optiune(o, "recent", "0")))
    mContinua = CLng(Val(Optiune(o, "continua", "0")))
    mLista = CLng(Val(Optiune(o, "lista", "0")))
    mNSist = Lista(Optiune(o, "sisteme", ""), 1)
    mNBlk = Lista(Optiune(o, "blocuri", ""), 2)
    mNSeg = Lista(Optiune(o, "segmente", Optiune(o, "blocuri", "")), 3)
    mSistem = Optiune(o, "sistem", "")
    mTichet = Optiune(o, "tichet", "")
    If Len(mSistem) = 0 Then
        If mNSist > 0 Then
            mSistem = mSist(1)
        Else
            mSistem = "S4"
        End If
    End If
End Sub

' Imparte lista cu "," in tabloul ales (1 = sisteme, 2 = blocuri, 3 = segmente); intoarce cate a pus.
Private Function Lista(ByVal s As String, ByVal tinta As Long) As Long
    Dim p As Variant, i As Long, n As Long, t As String, maxN As Long

    If Len(Trim$(s)) = 0 Then Exit Function
    maxN = MAX_BLK
    If tinta = 1 Then maxN = MAX_SIST
    p = Split(s, ",")
    For i = LBound(p) To UBound(p)
        t = Trim$(CStr(p(i)))
        If Len(t) > 0 And n < maxN Then
            n = n + 1
            Select Case tinta
                Case 1
                    mSist(n) = t
                Case 2
                    mBlk(n) = t
                Case Else
                    mSeg(n) = t
            End Select
        End If
    Next i
    Lista = n
End Function

' =====================================================================
'  Interne: elementele si fluxul
' =====================================================================
Private Sub Adauga(ByVal nume As String, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, _
                   ByVal pt10 As Long)
    Dim taiat As Boolean

    If Not mPlas Then Exit Sub
    If x < 0 Then
        w = w + x
        x = 0
        taiat = True
    End If
    If y < 0 Then
        h = h + y
        y = 0
        taiat = True
    End If
    If x + w > mW Then
        w = mW - x
        taiat = True
    End If
    If y + h > mH Then
        h = mH - y
        taiat = True
    End If
    If taiat Or w <= 0 Or h <= 0 Then mTaiate = mTaiate + 1
    If w <= 0 Or h <= 0 Then Exit Sub
    mRez = mRez & nume & "|" & x & "|" & y & "|" & w & "|" & h & "|" & pt10 & vbLf
End Sub

Private Sub FluxInceput(ByVal x0 As Long, ByVal y0 As Long, ByVal wMax As Long, ByVal hLinie As Long)
    mFx0 = x0
    mFx = x0
    mFy0 = y0
    mFy = y0
    mFw = wMax
    mFlh = hLinie
End Sub

Private Sub FluxRandNou()
    If mFx > mFx0 Then
        mFx = mFx0
        mFy = mFy + mFlh + 2
    End If
End Sub

Private Sub FluxElement(ByVal nume As String, ByVal w As Long, ByVal h As Long, ByVal pt10 As Long, ByVal gap As Long)
    If w > mFw Then w = mFw
    If mFx > mFx0 Then
        If mFx + gap + w > mFx0 + mFw Then
            FluxRandNou
        Else
            mFx = mFx + gap
        End If
    End If
    Adauga nume, mFx, mFy + (mFlh - h) \ 2, w, h, pt10
    mFx = mFx + w
End Sub

Private Function FluxInaltime() As Long
    FluxInaltime = mFy - mFy0 + mFlh
End Function

Private Function Mx(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then
        Mx = a
    Else
        Mx = b
    End If
End Function

' =====================================================================
'  Interne: zonele
' =====================================================================

' Bara de sus; intoarce y-ul de unde incepe continutul.
Private Function BaraSus(ByVal slim As Boolean) As Long
    Dim h As Long, ptT As Long, hI As Long, v As Long, v0 As Long, x As Long, i As Long
    Dim wT As Long, wV As Long, wS As Long, wM As Long, wF As Long, wTabs As Long, st As Long, dr As Long
    Dim tab1 As Long, tab2 As Long, tab3 As Long, tab4 As Long

    h = H_BARA
    ptT = 110
    v0 = 1
    If slim Then
        h = H_BARA_S
        ptT = 100
        v0 = 3
    End If
    hI = h - 8
    wT = LatimeText("ROBOT SAP", ptT, True) + 4
    wV = LatimeText("v3.42", 80, False) + 4
    wS = LatimeText(mSistem & " - XXX", 75, True) + 14
    wM = LatimeText("REAL", 75, True) + 14
    tab1 = LatimeText(ChrW(9881) & " Config", 90, False) + 12
    tab2 = LatimeText(ChrW(9776) & " Pasi", 90, False) + 12
    tab3 = LatimeText(ChrW(9636) & " Log", 90, False) + 12
    tab4 = LatimeText(ChrW(9638) & " Rezultate", 90, False) + 12
    wTabs = tab1 + tab2 + tab3 + tab4 + 6
    wF = LatimeText("Foi " & ChrW(9662), 90, False) + 16

    For v = v0 To 6
        Select Case v
            Case 1
                st = wT + 6 + wV + 6 + wS + 6 + wM
                dr = wTabs + 4 + LAT_ICON + 4 + LAT_ICON
            Case 2
                st = wT + 6 + wS + 6 + wM
                dr = wTabs + 4 + LAT_ICON + 4 + LAT_ICON
            Case 3
                st = wT + 6 + wS + 6 + wM
                dr = wF + 4 + LAT_ICON + 4 + LAT_ICON
            Case 4
                st = wT + 6 + wM
                dr = wF + 4 + LAT_ICON + 4 + LAT_ICON
            Case 5
                st = wT + 6 + wM
                dr = wF + 4 + LAT_ICON
            Case Else
                st = wM
                dr = wF + 4 + LAT_ICON
        End Select
        If 10 + st + 12 + dr + 10 <= mW Then Exit For
    Next v
    If v > 6 Then v = 6

    Adauga "pp_bara", 0, 0, mW, h, 0
    x = 10
    If v <= 5 Then
        Adauga "pp_titlu", x, (h - 16) \ 2, wT, 16, ptT
        x = x + wT + 6
    End If
    If v = 1 Then
        Adauga "pp_versiune", x, (h - 12) \ 2, wV, 12, 80
        x = x + wV + 6
    End If
    If v <= 3 Then
        Adauga "pp_sistem", x, (h - 14) \ 2, wS, 14, 75
        x = x + wS + 6
    End If
    Adauga "pp_mod", x, (h - 14) \ 2, wM, 14, 75

    x = mW - 10 - LAT_ICON
    Adauga "pp_unelte", x, (h - hI) \ 2, LAT_ICON, hI, 100
    If v <= 4 Then
        x = x - 4 - LAT_ICON
        Adauga "pp_concentrare", x, (h - hI) \ 2, LAT_ICON, hI, 100
    End If
    If v <= 2 Then
        x = x - 4 - tab4
        Adauga "pp_tab_rezultate", x, (h - hI) \ 2, tab4, hI, 90
        x = x - 2 - tab3
        Adauga "pp_tab_log", x, (h - hI) \ 2, tab3, hI, 90
        x = x - 2 - tab2
        Adauga "pp_tab_pasi", x, (h - hI) \ 2, tab2, hI, 90
        x = x - 2 - tab1
        Adauga "pp_tab_config", x, (h - hI) \ 2, tab1, hI, 90
    Else
        x = x - 4 - wF
        Adauga "pp_foi", x, (h - hI) \ 2, wF, hI, 90
    End If

    If mReal Then
        Adauga "pp_linie_real", 0, h, mW, H_LINIE_REAL, 0
        h = h + H_LINIE_REAL
    End If
    BaraSus = h + SP
End Function

' Starea rularii; marime: "big" | "norm" | "comp" | "mini". Intoarce inaltimea cardului.
Private Function ZonaStare(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal marime As String, _
                           ByVal etichete As Boolean) As Long
    Dim cx As Long, cw As Long, cy As Long, ptW As Long, hL As Long, wT As Long, wC As Long
    Dim i As Long, segW As Long, c3 As Long, hv As Long, ptv As Long

    cx = x + CPX
    cw = w - 2 * CPX
    cy = y + CPY
    Select Case marime
        Case "big"
            ptW = 190
        Case "norm"
            ptW = 150
        Case Else
            ptW = 130
    End Select
    If ptW < mMinStare Then ptW = mMinStare
    hL = ptW * 14 \ 100

    Adauga "pp_stare_punct", cx, cy + (hL - 8) \ 2, 8, 8, 0
    wT = 0
    If mStare <> "pregatit" Then wT = LatimeText("00:00:00", 90, False) + 4
    wC = LatimeText(TextStare(mStare, mContinua), ptW, True) + 6
    If wC > cw - 14 - wT - 6 Then wC = cw - 14 - wT - 6
    Adauga "pp_stare_cuvant", cx + 14, cy, wC, hL, ptW
    If wT > 0 Then Adauga "pp_stare_timp", cx + cw - wT, cy + (hL - 14) \ 2, wT, 14, 90
    cy = cy + hL + 3
    Adauga "pp_stare_detaliu", cx, cy, cw, 14, 100
    cy = cy + 14

    If marime <> "mini" Then
        If mNSeg > 0 Then
            cy = cy + 8
            segW = (cw - (mNSeg - 1) * 3) \ mNSeg
            For i = 1 To mNSeg
                Adauga "pp_seg_" & i, cx + (i - 1) * (segW + 3), cy, segW, H_PISTA, 0
            Next i
            cy = cy + H_PISTA
            If etichete And segW >= 40 Then
                For i = 1 To mNSeg
                    Adauga "pp_seg_et_" & i, cx + (i - 1) * (segW + 3), cy + 2, segW, 11, 75
                Next i
                cy = cy + 13
            End If
        End If
        cy = cy + 4
        Adauga "pp_pas", cx, cy, cw \ 2, 12, 85
        Adauga "pp_bloc", cx + cw \ 2 + 4, cy, cw - cw \ 2 - 4, 12, 85
        cy = cy + 12
        If marime = "comp" Then
            cy = cy + 4
            Adauga "pp_cifre_linie", cx, cy, cw, 12, 90
            cy = cy + 12
        Else
            cy = cy + 8
            If mStare = "pregatit" Then
                Adauga "pp_cifre_titlu", cx, cy, cw, 11, 75
                cy = cy + 14
            End If
            c3 = (cw - 12) \ 3
            hv = 24
            ptv = 180
            If marime = "big" Then
                hv = 28
                ptv = 220
            End If
            Adauga "pp_comenzi_et", cx, cy, c3, 10, 75
            Adauga "pp_facturi_et", cx + c3 + 6, cy, c3, 10, 75
            Adauga "pp_tichet_et", cx + 2 * (c3 + 6), cy, cw - 2 * (c3 + 6), 10, 75
            Adauga "pp_comenzi", cx, cy + 12, c3, hv, ptv
            Adauga "pp_facturi", cx + c3 + 6, cy + 12, c3, hv, ptv
            Adauga "pp_tichet", cx + 2 * (c3 + 6), cy + 12, cw - 2 * (c3 + 6), hv, 120
            cy = cy + 12 + hv
        End If
    End If
    If mAtentie Then
        cy = cy + 6
        Adauga "pp_atentie", cx, cy, cw, 16, 90
        cy = cy + 16
    End If
    cy = cy + CPY
    Adauga "pp_stare_card", x, y, w, cy - y, 0
    ZonaStare = cy - y
End Function

' Butoanele; tip: "full" (rand + Alte moduri) | "stack" (unul sub altul) | "row" (rand). minim: fara texte.
Private Function ZonaButoane(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal tip As String, _
                             ByVal minim As Boolean) As Long
    Dim cy As Long, wA As Long, wP As Long, wS As Long

    cy = y
    If mStare = "oprit" Then
        wA = LatimeText("alt pas...", 90, True) + 8
        Adauga "pp_continua", x, cy, w - wA - 8, H_BTN, 120
        Adauga "pp_continua_alt", x + w - wA, cy + (H_BTN - 16) \ 2, wA, 16, 90
        cy = cy + H_BTN + 6
    End If
    ' v3.77: lista de tichete oprita (sau tichetul terminat cu Continua de la pasul): Continua lista cu tichetele ramase.
    ' Pe ferestrele mici ("row") nu incape: ramane in meniul Unelte (Continua lista de tichete).
    If mLista > 0 And Not minim And tip <> "row" And (mStare = "oprit" Or mStare = "gata" Or mStare = "stoptest") Then
        Adauga "pp_continua_lista", x, cy, w, H_BTN2, 110
        cy = cy + H_BTN2 + 6
    End If
    ' v3.80: pe tichete, SENTRY MODE sta langa OPRESTE (acelasi rand, aceeasi inaltime: aranjarea nu se muta)
    If tip = "stack" Then
        Adauga "pp_porneste", x, cy, w, H_BTN, 120
        cy = cy + H_BTN + 6
        If mFis Then
            Adauga "pp_opreste", x, cy, w, H_BTN, 120
        Else
            wS = (w - 6) \ 2
            Adauga "pp_sentry", x, cy, wS, H_BTN, 110
            Adauga "pp_opreste", x + wS + 6, cy, w - wS - 6, H_BTN, 120
        End If
        cy = cy + H_BTN
    ElseIf mFis Then
        wP = (w - 6) * 2 \ 3
        Adauga "pp_porneste", x, cy, wP, H_BTN, 120
        Adauga "pp_opreste", x + wP + 6, cy, w - wP - 6, H_BTN, 120
        cy = cy + H_BTN
    Else
        wP = (w - 12) * 2 \ 5
        wS = (w - 12) \ 3
        Adauga "pp_porneste", x, cy, wP, H_BTN, 120
        Adauga "pp_sentry", x + wP + 6, cy, wS, H_BTN, 110
        Adauga "pp_opreste", x + wP + wS + 12, cy, w - wP - wS - 12, H_BTN, 120
        cy = cy + H_BTN
    End If
    If minim Then
        ZonaButoane = cy - y
        Exit Function
    End If
    If mReal Then
        cy = cy + 6
        Adauga "pp_avert_real", x, cy, w, 20, 90
        cy = cy + 20
    End If
    If mStare = "ruleaza" Then
        cy = cy + 6
        Adauga "pp_nota", x, cy, w, 14, 85
        cy = cy + 14
    ElseIf tip = "full" Then
        cy = cy + 6
        wA = LatimeText("Alte moduri " & ChrW(9662), 90, True) + 8
        Adauga "pp_moduri", x + w - wA, cy, wA, 16, 90
        cy = cy + 16
    End If
    ZonaButoane = cy - y
End Function

' Configurarea. modCfg: 1 o coloana, 2 doua coloane, 3 / 4 la fel dar compact, 5 / 6 compact cu PORNESTE / OPRESTE
' in antet. antet: 0 normal, 1 cu "Restrange", 2 cu "Inapoi". Intoarce inaltimea cardului.
Private Function ZonaConfig(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal modCfg As Long, _
                            ByVal antet As Long) As Long
    Dim cx As Long, cw As Long, cy As Long, hA As Long, xa As Long, xd As Long, wt As Long
    Dim doua As Boolean, compact As Boolean, cuBut As Boolean, colW As Long, yl As Long, yr As Long

    doua = (modCfg = 2 Or modCfg = 4 Or modCfg = 6)
    compact = (modCfg >= 3)
    cuBut = (modCfg >= 5)
    cx = x + CPX
    cw = w - 2 * CPX
    cy = y + CPY
    hA = 14
    If cuBut Then hA = H_BTN2

    xa = cx
    If antet = 2 Then
        wt = LatimeText(ChrW(8592) & " Inapoi", 90, True) + 6
        Adauga "pp_inapoi", xa, cy + (hA - 16) \ 2, wt, 16, 90
        xa = xa + wt + 10
    End If
    xd = cx + cw
    If cuBut Then
        Adauga "pp_opreste", xd - 40, cy, 40, H_BTN2, 120
        xd = xd - 46
        If mStare = "oprit" Then
            wt = LatimeText(ChrW(9654) & " 999", 120, True) + 12
            Adauga "pp_continua", xd - wt, cy, wt, H_BTN2, 120
            xd = xd - wt - 6
        Else
            Adauga "pp_porneste", xd - 40, cy, 40, H_BTN2, 120
            xd = xd - 46
        End If
    End If
    If mStare = "ruleaza" Then
        wt = LatimeText("Blocata cat ruleaza", 85, True) + 4
        If wt > xd - xa - 4 Then wt = xd - xa - 4
        Adauga "pp_cfg_blocata", xd - wt, cy + (hA - 12) \ 2, wt, 12, 85
        xd = xd - wt - 8
    ElseIf antet = 1 Then
        wt = LatimeText("Restrange " & ChrW(9652), 90, True) + 4
        Adauga "pp_cfg_restrange", xd - wt, cy + (hA - 16) \ 2, wt, 16, 90
        xd = xd - wt - 8
    End If
    If Not cuBut Then
        wt = LatimeText("CONFIGURARE RULARE", 75, True) + 4
        If wt > xd - xa Then wt = xd - xa
        Adauga "pp_cfg_titlu", xa, cy + (hA - 12) \ 2, wt, 12, 75
    End If
    cy = cy + hA + 6

    If doua Then
        colW = (cw - 14) \ 2
        yl = cy
        yr = cy
        yl = yl + RandConfig("sistem", cx, yl, colW, compact)
        yl = yl + RandConfig("sursa", cx, yl, colW, compact)
        yl = yl + RandConfig("fisier", cx, yl, colW, compact)
        yr = yr + RandConfig("mod", cx + colW + 14, yr, cw - colW - 14, compact)
        yr = yr + RandConfig("oprire", cx + colW + 14, yr, cw - colW - 14, compact)
        cy = Mx(yl, yr)
    Else
        cy = cy + RandConfig("sistem", cx, cy, cw, compact)
        cy = cy + RandConfig("sursa", cx, cy, cw, compact)
        cy = cy + RandConfig("fisier", cx, cy, cw, compact)
        cy = cy + RandConfig("mod", cx, cy, cw, compact)
        cy = cy + RandConfig("oprire", cx, cy, cw, compact)
    End If
    cy = cy + RandConfig("blocuri", cx, cy, cw, compact)
    cy = cy + CPY
    Adauga "pp_cfg_card", x, y, w, cy - y, 0
    ZonaConfig = cy - y
End Function

' Un rand al configurarii: eticheta + elementele lui in flux. Intoarce inaltimea randului.
Private Function RandConfig(ByVal cheie As String, ByVal x As Long, ByVal y As Long, ByVal w As Long, _
                            ByVal compact As Boolean) As Long
    Dim hR As Long, hl As Long, hS As Long, hC As Long, pt As Long, i As Long, t As String, bif As String

    hR = H_RAND
    hl = 20
    hS = H_SEG
    hC = H_CHIP
    pt = 90
    If compact Then
        hR = H_RAND_C
        hl = 16
        hS = H_SEG_C
        hC = H_CHIP_C
        pt = 85
    End If
    bif = ChrW(10004) & " "
    Adauga "pp_cfg_et_" & cheie, x, y + (hR - 14) \ 2, LAT_ET, 14, 90
    FluxInceput x + LAT_ET + 6, y + (hR - hl) \ 2, w - LAT_ET - 6, hl

    Select Case cheie
        Case "sistem"
            For i = 1 To mNSist
                FluxElement "pp_sys_" & i, LatimeText(bif & mSist(i), pt, True) + 14, hS, pt, IIf(i = 1, 0, 2)
            Next i
            If Not compact Then FluxElement "pp_sys_nota", LatimeText("dupa formular", 85, False) + 4, 14, 85, 8
            FluxElement "pp_sys_nou", LatimeText("+ Sistem nou", pt, True) + 4, 16, pt, 8
        Case "sursa"
            FluxElement "pp_sursa_tichete", LatimeText(bif & "Tichete", pt, True) + 14, hS, pt, 0
            FluxElement "pp_sursa_fisiere", LatimeText(bif & "Fisiere", pt, True) + 14, hS, pt, 2
        Case "fisier"
            If Not mFis Then                        ' in Tichete randul alege tichetul (v3.46); eticheta devine "Tichet"
                FluxElement "pp_tic_primul", LatimeText(bif & "Primul Open", pt, True) + 14, hS, pt, 0
                If Len(mTichet) = 0 Then
                    FluxElement "pp_tic_toate", LatimeText(ChrW(9744) & " Toate tichetele?", pt, True) + 14, hS, pt, 2
                End If
                FluxElement "pp_tic_ales", LatimeText(bif & TextTichetAles(mTichet), pt, True) + 14, hS, pt, 2
            Else
                FluxElement "pp_fis_auto", LatimeText(bif & "Ultimul", pt, True) + 14, hS, pt, 0
                FluxElement "pp_fis_manual", LatimeText(bif & "Aleg eu", pt, True) + 14, hS, pt, 2
                FluxElement "pp_fis_alege", LatimeText("Alege...", pt, True) + 16, hS, pt, 6
                FluxElement "pp_fis_reimprospateaza", 22, hS, 100, 4
                FluxElement "pp_fis_downloads", LatimeText("Downloads", pt, True) + 4, 16, pt, 6
                If mSablon Then FluxElement "pp_fis_sablon", LatimeText("Sablon fisier", pt, True) + 16, hS, pt, 6
                FluxRandNou
                FluxElement "pp_fis_nume", mFw, 16, 100, 0
                FluxRandNou
                FluxElement "pp_fis_detalii", mFw, 14, 85, 0
                FluxRandNou                         ' starea fisierului (de ex. formularul recunoscut) pe randul ei, intreaga
                FluxElement "pp_fis_stare", mFw, 14, 85, 0
            End If
        Case "mod"
            FluxElement "pp_mod_test", LatimeText(bif & "Test", pt, True) + 14, hS, pt, 0
            FluxElement "pp_mod_real", LatimeText(bif & "Real", pt, True) + 14, hS, pt, 2
        Case "oprire"
            FluxElement "pp_oprire", LatimeText("dupa pasul 999 " & ChrW(9998), pt, True) + 4, 16, pt, 0
        Case Else
            If mNBlk = 0 Then
                FluxElement "pp_blk_nota", LatimeText("fara blocuri: ruleaza toti pasii activi", 85, False) + 4, 14, 85, 0
            Else
                For i = 1 To mNBlk
                    t = mBlk(i)
                    If compact Then t = EtichetaScurta(t)
                    FluxElement "pp_blk_" & i, LatimeText(bif & t, 85, True) + 12, hC, 85, IIf(i = 1, 0, 4)
                Next i
            End If
    End Select
    RandConfig = Mx(hR, FluxInaltime() + (hR - hl))
End Function

' Rezumatul configurarii, un rand. Intoarce inaltimea.
Private Function ZonaRezumat(ByVal x As Long, ByVal y As Long, ByVal w As Long) As Long
    Dim wM As Long

    wM = LatimeText("Modifica " & ChrW(9662), 90, True) + 6
    Adauga "pp_rezumat_text", x + 10, y + 6, w - 20 - wM - 8, 16, 90
    Adauga "pp_modifica", x + w - 10 - wM, y + 6, wM, 16, 90
    Adauga "pp_rezumat", x, y, w, 28, 0
    ZonaRezumat = 28
End Function

' Ultimele fisiere: titlu + 5 coloane (antet + 3 randuri fiecare). Intoarce inaltimea.
Private Function ZonaRecent(ByVal x As Long, ByVal y As Long, ByVal w As Long) As Long
    Dim cx As Long, cw As Long, cy As Long, c1 As Long, c2 As Long, c3 As Long, c4 As Long, c5 As Long

    cx = x + CPX
    cw = w - 2 * CPX
    cy = y + CPY
    Adauga "pp_recent_titlu", cx, cy, cw, 11, 75
    cy = cy + 15
    c1 = cw * 36 \ 100
    c2 = cw * 20 \ 100
    c4 = cw * 9 \ 100
    c5 = cw * 10 \ 100
    c3 = cw - c1 - c2 - c4 - c5 - 4 * 6
    Adauga "pp_recent_col_1", cx, cy, c1, 54, 85
    Adauga "pp_recent_col_2", cx + c1 + 6, cy, c2, 54, 85
    Adauga "pp_recent_col_3", cx + c1 + c2 + 12, cy, c3, 54, 85
    Adauga "pp_recent_col_4", cx + c1 + c2 + c3 + 18, cy, c4, 54, 85
    Adauga "pp_recent_col_5", cx + c1 + c2 + c3 + c4 + 24, cy, c5, 54, 85
    cy = cy + 54 + CPY
    Adauga "pp_recent_card", x, y, w, cy - y, 0
    ZonaRecent = cy - y
End Function

Private Sub PuneCopyright(ByVal jos As Long)
    Dim w As Long

    w = LatimeText(TEXT_COPYRIGHT, 75, False) + 4
    If mH - SP - 12 >= jos And w <= mW - 2 * SP Then Adauga "pp_copyright", mW - SP - w, mH - SP - 12, w, 12, 75
End Sub

' =====================================================================
'  Interne: treptele
' =====================================================================

' O singura coloana (M si S inalt). In "pagina", configurarea ia locul starii.
Private Function PuneColoana(ByVal slim As Boolean, ByVal marime As String, ByVal etichete As Boolean, _
                             ByVal tipBut As String, ByVal minim As Boolean, ByVal modCfg As Long, _
                             ByVal antet As Long, ByVal recente As Boolean, ByVal pagina As Boolean) As Long
    Dim y As Long, w As Long

    y = BaraSus(slim)
    w = mW - 2 * SP
    If pagina Then
        y = y + ZonaConfig(SP, y, w, modCfg, antet) + SP
        If modCfg < 5 Then y = y + ZonaButoane(SP, y, w, tipBut, minim) + SP
    Else
        y = y + ZonaStare(SP, y, w, marime, etichete) + SP
        y = y + ZonaButoane(SP, y, w, tipBut, minim) + SP
        If modCfg = 0 Then
            y = y + ZonaRezumat(SP, y, w) + SP
        ElseIf modCfg > 0 Then
            y = y + ZonaConfig(SP, y, w, modCfg, antet) + SP
        End If
        If recente Then y = y + ZonaRecent(SP, y, w) + SP
    End If
    PuneColoana = y
End Function

Private Sub AranjeazaColoana(ByVal slim As Boolean, ByVal etichete As Boolean)
    Dim cm As Long, ant As Long, rec As Boolean, v As Long, jos As Long

    cm = 0
    If mH >= PRAG_CFG_INTREG Then
        cm = 1
    ElseIf mH >= PRAG_CFG_DOUA_H And mW >= PRAG_CFG_DOUA_W Then
        cm = 2
    End If
    ant = 0
    If mDeschis And cm = 0 Then
        cm = 1
        If mW >= PRAG_CFG_DOUA_W Then cm = 2
        ant = 1
    End If
    rec = (mH >= PRAG_RECENT_M And mRecent > 0)
    For v = 1 To 5
        mPlas = False
        If VariantaColoana(v, slim, etichete, cm, ant, rec) <= mH Then Exit For
    Next v
    If v > 5 Then v = 5
    mPlas = True
    jos = VariantaColoana(v, slim, etichete, cm, ant, rec)
    PuneCopyright jos
End Sub

Private Function VariantaColoana(ByVal v As Long, ByVal slim As Boolean, ByVal etichete As Boolean, _
                                 ByVal cm As Long, ByVal ant As Long, ByVal rec As Boolean) As Long
    If mDeschis Then
        Select Case v
            Case 1
                VariantaColoana = PuneColoana(slim, "norm", etichete, "full", False, cm, ant, rec, False)
            Case 2
                VariantaColoana = PuneColoana(slim, "comp", False, "full", False, cm, ant, False, False)
            Case 3
                VariantaColoana = PuneColoana(slim, "", False, "full", False, cm, 2, False, True)
            Case 4
                VariantaColoana = PuneColoana(slim, "", False, "row", False, cm + 2, 2, False, True)
            Case Else
                VariantaColoana = PuneColoana(slim, "", False, "row", False, 5, 2, False, True)
        End Select
    Else
        Select Case v
            Case 1
                VariantaColoana = PuneColoana(slim, "norm", etichete, "full", False, cm, 0, rec, False)
            Case 2
                VariantaColoana = PuneColoana(slim, "comp", False, "full", False, cm, 0, rec, False)
            Case 3
                VariantaColoana = PuneColoana(slim, "norm", etichete, "full", False, 0, 0, False, False)
            Case 4
                VariantaColoana = PuneColoana(slim, "comp", False, "full", False, 0, 0, False, False)
            Case Else
                VariantaColoana = PuneColoana(slim, "mini", False, "row", True, 0, 0, False, False)
        End Select
    End If
End Function

' S (fereastra joasa si ingusta): bara ingusta, stare compacta, butoane pe rand, rezumat.
Private Sub AranjeazaS()
    Dim v As Long, n As Long

    n = 4
    If mDeschis Then n = 3
    For v = 1 To n
        mPlas = False
        If VariantaS(v) <= mH Then Exit For
    Next v
    If v > n Then v = n
    mPlas = True
    VariantaS v
End Sub

Private Function VariantaS(ByVal v As Long) As Long
    If mDeschis Then
        Select Case v
            Case 1
                VariantaS = PuneColoana(True, "", False, "row", False, 1, 2, False, True)
            Case 2
                VariantaS = PuneColoana(True, "", False, "row", False, 3, 2, False, True)
            Case Else
                VariantaS = PuneColoana(True, "", False, "row", False, 5, 2, False, True)
        End Select
    Else
        Select Case v
            Case 1
                VariantaS = PuneColoana(True, "comp", False, "row", False, 0, 0, False, False)
            Case 2
                VariantaS = PuneColoana(True, "comp", False, "row", False, -1, 0, False, False)
            Case 3
                VariantaS = PuneColoana(True, "mini", False, "row", False, -1, 0, False, False)
            Case Else
                VariantaS = PuneColoana(True, "mini", False, "row", True, -1, 0, False, False)
        End Select
    End If
End Function

' SL (fereastra joasa si lata): starea in stanga, butoanele unul sub altul in dreapta, rezumat dedesubt.
Private Function PuneSL(ByVal marime As String, ByVal etichete As Boolean, ByVal minim As Boolean, _
                        ByVal rezumat As Boolean) As Long
    Dim y0 As Long, wl As Long, xr As Long, wr As Long, y As Long

    y0 = BaraSus(True)
    wl = (mW - 3 * SP) * 3 \ 5
    xr = SP + wl + SP
    wr = mW - SP - xr
    y = y0 + Mx(ZonaStare(SP, y0, wl, marime, etichete), ZonaButoane(xr, y0, wr, "stack", minim)) + SP
    If rezumat Then y = y + ZonaRezumat(SP, y, mW - 2 * SP) + SP
    PuneSL = y
End Function

Private Sub AranjeazaSL()
    Dim v As Long, n As Long

    n = 4
    If mDeschis Then n = 3
    For v = 1 To n
        mPlas = False
        If VariantaSL(v) <= mH Then Exit For
    Next v
    If v > n Then v = n
    mPlas = True
    VariantaSL v
End Sub

Private Function VariantaSL(ByVal v As Long) As Long
    Dim m As String

    If mDeschis Then
        Select Case v
            Case 1
                VariantaSL = PuneColoana(True, "", False, "row", False, 2, 2, False, True)
            Case 2
                VariantaSL = PuneColoana(True, "", False, "row", False, 4, 2, False, True)
            Case Else
                VariantaSL = PuneColoana(True, "", False, "row", False, 6, 2, False, True)
        End Select
    Else
        m = "comp"
        If mH >= PRAG_SL_NORM Then m = "norm"
        Select Case v
            Case 1
                VariantaSL = PuneSL(m, (mH >= PRAG_SL_ETICHETE), False, True)
            Case 2
                VariantaSL = PuneSL("comp", False, False, True)
            Case 3
                VariantaSL = PuneSL("comp", False, False, False)
            Case Else
                VariantaSL = PuneSL("mini", False, True, False)
        End Select
    End If
End Function

' L (lat): doua coloane, starea + butoanele + ultimele fisiere | configurarea.
Private Function PuneL(ByVal marime As String, ByVal rec As Boolean, ByVal modCfg As Long) As Long
    Dim y0 As Long, wl As Long, xr As Long, wr As Long, yl As Long, yr As Long

    y0 = BaraSus(False)
    wl = (mW - 3 * SP) * 13 \ 23
    xr = SP + wl + SP
    wr = mW - SP - xr
    yl = y0 + ZonaStare(SP, y0, wl, marime, True) + SP
    yl = yl + ZonaButoane(SP, yl, wl, "full", False) + SP
    If rec Then yl = yl + ZonaRecent(SP, yl, wl) + SP
    If modCfg = 0 Then
        yr = y0 + ZonaRezumat(xr, y0, wr) + SP
    Else
        yr = y0 + ZonaConfig(xr, y0, wr, modCfg, 0) + SP
    End If
    PuneL = Mx(yl, yr)
End Function

Private Sub AranjeazaL()
    Dim v As Long, jos As Long

    For v = 1 To 5
        mPlas = False
        If VariantaL(v) <= mH Then Exit For
    Next v
    If v > 5 Then v = 5
    mPlas = True
    jos = VariantaL(v)
    PuneCopyright jos
End Sub

Private Function VariantaL(ByVal v As Long) As Long
    Dim rec As Boolean

    rec = (mRecent > 0)
    Select Case v
        Case 1
            VariantaL = PuneL("big", rec, 1)
        Case 2
            VariantaL = PuneL("norm", rec, 1)
        Case 3
            VariantaL = PuneL("norm", False, 1)
        Case 4
            VariantaL = PuneL("norm", False, 3)
        Case Else
            VariantaL = PuneL("comp", False, 0)
    End Select
End Function

' XS: o banda: identitatea, starea cu bara, PORNESTE / Continua si OPRESTE.
Private Sub PuneXS()
    Dim bh As Long, by As Long, xb As Long, wP As Long, xl As Long, xr As Long, mxx As Long, mww As Long
    Dim yy As Long, wc As Long, wPas As Long, wCif As Long, i As Long, segW As Long, hM As Long

    Adauga "pp_banda", 0, 0, mW, mH, 0
    bh = mH - 16
    If bh > H_BTN Then bh = H_BTN
    by = (mH - bh) \ 2
    xb = mW - 10 - 40
    Adauga "pp_opreste", xb, by, 40, bh, 120
    If mStare = "oprit" Then
        wP = LatimeText(ChrW(9654) & " 999", 120, True) + 12
        xb = xb - 6 - wP
        Adauga "pp_continua", xb, by, wP, bh, 120
    Else
        wP = 40
        xb = xb - 6 - wP
        Adauga "pp_porneste", xb, by, wP, bh, 120
    End If
    xr = xb - 12
    xl = 10
    If mW >= 420 Then
        wc = LatimeText("ROBOT SAP", 100, True) + 4
        yy = (mH - 32) \ 2
        Adauga "pp_titlu", xl, yy, wc, 14, 100
        Adauga "pp_mod", xl, yy + 18, LatimeText("REAL", 75, True) + 14, 14, 75
        xl = xl + wc + 14
    ElseIf mW >= 260 Then
        wc = LatimeText("REAL", 75, True) + 14
        Adauga "pp_mod", xl, (mH - 14) \ 2, wc, 14, 75
        xl = xl + wc + 12
    End If
    If xr - xl >= 152 Then
        Adauga "pp_unelte", xr - LAT_ICON, (mH - LAT_ICON) \ 2, LAT_ICON, LAT_ICON, 100
        xr = xr - LAT_ICON - 10
    End If
    mxx = xl
    mww = xr - xl
    If mww < 60 Then Exit Sub

    hM = 18 + 4 + H_PISTA
    If mH - 16 >= hM + 4 + 14 Then hM = hM + 4 + 14
    yy = (mH - hM) \ 2
    Adauga "pp_stare_punct", mxx, yy + 5, 8, 8, 0
    wc = LatimeText(TextStare(mStare, mContinua), 120, True) + 6
    If wc > mww - 14 Then wc = mww - 14
    Adauga "pp_stare_cuvant", mxx + 14, yy, wc, 18, 120
    wPas = LatimeText("999 / 999", 90, False) + 4
    wCif = LatimeText("999 comenzi - 999 facturi", 90, False) + 4
    If 14 + wc + 8 + wPas <= mww Then Adauga "pp_pas", mxx + 14 + wc + 8, yy + 3, wPas, 13, 90
    If 14 + wc + 8 + wPas + 12 + wCif <= mww Then Adauga "pp_cifre_linie", mxx + mww - wCif, yy + 3, wCif, 13, 90
    yy = yy + 18 + 4
    If mNSeg > 0 Then
        segW = (mww - (mNSeg - 1) * 3) \ mNSeg
        If segW >= 4 Then
            For i = 1 To mNSeg
                Adauga "pp_seg_" & i, mxx + (i - 1) * (segW + 3), yy, segW, H_PISTA, 0
            Next i
        End If
    End If
    yy = yy + H_PISTA
    If hM > 18 + 4 + H_PISTA Then Adauga "pp_stare_detaliu", mxx, yy + 4, mww, 14, 90
End Sub
