Attribute VB_Name = "SablonLogica"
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
'  SablonLogica - formularele de intrare (de ex. PPT Manual, foaia
'  "Einzelbeauftragung"): ce celule sunt etichete si ce celule sunt
'  date, cum se numeste fiecare camp, daca un fisier are acelasi format
'  ca sablonul invatat si cum se scrie o valoare in SAP.
'
'  Doar logica: primeste tablouri cu continutul foii, nu citeste foi si
'  nu apeleaza Windows (se testeaza si fara Excel). Citirea fisierelor,
'  foaia Sabloane si butoanele sunt in modulul Sabloane.
'
'  Etichete = textele fixe ale formularului (blocate, fara formula).
'  Date     = celulele de completat (deblocate, cu lista/validare) si
'             celulele calculate (formule). In formularele fara celule
'             deblocate, etichete = primul text din rand, textele cu ":"
'             si cele ingrosate.
'  Numele unui camp = eticheta din stanga lui, sau capul de coloana daca
'  e intr-un tabel ("Menge [1]" = coloana Menge, primul rand al tabelului).
' =====================================================================

' Campurile gasite (tabloul "campuri", randuri 1..n)
Public Const CA_NUME As Long = 1
Public Const CA_RAND As Long = 2
Public Const CA_COL As Long = 3
Public Const CA_ETICHETA As Long = 4     ' eticheta din care vine numele
Public Const CA_TIP As Long = 5          ' TEXT, NUMAR, DATA, GOL
Public Const CA_FORMULA As Long = 6      ' True = celula calculata
Public Const CA_INDEX As Long = 7        ' randul in tabel (0 = nu e in tabel)
Public Const CA_NR_COL As Long = 7

' Etichetele (amprenta formularului)
Public Const ET_RAND As Long = 1
Public Const ET_COL As Long = 2
Public Const ET_TEXT As Long = 3
Public Const ET_NR_COL As Long = 3

' Rezultatul recunoasterii
Public Const REC_DA As String = "RECUNOSCUT"
Public Const REC_VARIANTA As String = "VARIANTA"
Public Const REC_NU As String = "NIMIC"

' Etichetele mai lungi de atat sunt explicatii (pot fi reformulate): conteaza mai putin
Public Const LUNG_ETICHETA As Long = 60
' Cel putin atatea etichete regasite (oriunde) ca un fisier sa fie o varianta a sablonului
Private Const PRAG_VARIANTA As Double = 0.5
Public Const DEC_LIPSA As Long = -1000000
Public Const SABLON_MOBIL As String = "MOBIL"   ' randul SABLON, coloana Celula: randuri mutate acceptate     ' eticheta negasita in coloana ei (DecalajeEtichete)
' PT (v3.95): formular fara PO (alta combinatie decat ZLA8 / SAN): avertisment cu atatea secunde, apoi continua
Public Const SECUNDE_FARA_PO_PT As Long = 60
' PT (v4.11): referinta scrisa in Purch. Order No. la ZLA7 / SWP, cel mult atatea caractere (campul SAP are 35)
Public Const REFERINTA_PT_MAX As Long = 34

Private Const K_GOL As Long = 0
Private Const K_ETICHETA As Long = 1
Private Const K_VALOARE As Long = 2      ' completat sau calculat
Private Const K_INTRARE As Long = 3      ' de completat, gol acum
Private Const K_DECOR As Long = 4        ' simbol, sageata
Private Const K_PARTE As Long = 5        ' parte dintr-o zona imbinata (nu ancora)

' =====================================================================
'  1. Analiza foii: campuri si etichete
'   V(r,c)   valorile          F(r,c)  True = formula
'   B(r,c)   True = blocata    DV(r,c) True = are validare (lista etc.)
'   G(r,c)   True = ingrosat   AR(r,c), AC(r,c) = ancora zonei imbinate
' =====================================================================
Public Sub AnalizeazaFoaie(ByRef V As Variant, ByRef F As Variant, ByRef B As Variant, ByRef DV As Variant, _
                           ByRef G As Variant, ByRef AR As Variant, ByRef AC As Variant, _
                           ByVal nR As Long, ByVal nC As Long, _
                           ByRef campuri As Variant, ByRef nCampuri As Long, _
                           ByRef etichete As Variant, ByRef nEtichete As Long)
    Dim K() As Long
    Dim antet() As Long, indexT() As Long, nTabel() As Long
    Dim r As Long, c As Long, n As Long, h As Long
    Dim nDeblocate As Long
    Dim cuBlocari As Boolean
    Dim primaCol() As Long
    Dim eticheta As String, nume As String, tip As String
    Dim idx As Long
    Dim C1() As Variant, E1() As Variant

    ReDim K(1 To nR, 1 To nC)
    ReDim antet(1 To nR)
    ReDim indexT(1 To nR)
    ReDim nTabel(1 To nR)
    ReDim primaCol(1 To nR)

    ' formularul foloseste celule deblocate pentru date?
    For r = 1 To nR
        For c = 1 To nC
            If EsteAncora(AR, AC, r, c) Then
                If Not EsteGol(V(r, c)) And Not CBool(B(r, c)) Then nDeblocate = nDeblocate + 1
                If primaCol(r) = 0 And Not EsteGol(V(r, c)) Then primaCol(r) = c
            End If
        Next c
    Next r
    cuBlocari = (nDeblocate >= 3)

    ' felul fiecarei celule
    For r = 1 To nR
        For c = 1 To nC
            K(r, c) = FelCelula(V, F, B, DV, G, AR, AC, r, c, cuBlocari, primaCol(r))
        Next c
    Next r

    ' tabelele: un rand cu cel putin 3 etichete si date dedesubt
    For r = 1 To nR
        If antet(r) = 0 Then
            If EsteRandAntet(V, K, nC, r) Then MarcheazaTabel V, K, AR, AC, nR, nC, r, antet, indexT, nTabel
        End If
    Next r

    ' campurile
    ReDim C1(1 To CA_NR_COL, 1 To 16)
    n = 0
    For r = 1 To nR
        For c = 1 To nC
            If K(r, c) = K_VALOARE Or K(r, c) = K_INTRARE Then
                eticheta = ""
                idx = 0
                h = antet(r)
                If h > 0 Then
                    eticheta = EtichetaAntet(V, K, AR, AC, h, c)
                    If Len(eticheta) > 0 And nTabel(h) > 1 Then idx = indexT(r)
                End If
                If Len(eticheta) = 0 Then eticheta = EtichetaRand(V, K, AR, AC, r, c)
                If Len(eticheta) = 0 Then eticheta = EtichetaSus(V, K, AR, AC, r, c)

                If Len(eticheta) > 0 Or K(r, c) = K_VALOARE Then
                    nume = CurataNume(eticheta)
                    If idx > 0 Then nume = nume & " [" & idx & "]"
                    If Len(nume) = 0 Then nume = Adresa(r, c)
                    If NumeFolosit(C1, n, nume) Then nume = nume & " " & Adresa(r, c)

                    If EsteGol(V(r, c)) Then
                        tip = "GOL"
                    ElseIf VarType(V(r, c)) = vbString Then
                        tip = "TEXT"
                    ElseIf VarType(V(r, c)) = vbDate Then
                        tip = "DATA"
                    ElseIf IsError(V(r, c)) Then
                        tip = "EROARE"
                    Else
                        tip = "NUMAR"
                    End If

                    n = n + 1
                    If n > UBound(C1, 2) Then
                        ReDim Preserve C1(1 To CA_NR_COL, 1 To 2 * n)
                    End If
                    C1(CA_NUME, n) = nume
                    C1(CA_RAND, n) = r
                    C1(CA_COL, n) = c
                    C1(CA_ETICHETA, n) = eticheta
                    C1(CA_TIP, n) = tip
                    C1(CA_FORMULA, n) = CBool(F(r, c))
                    C1(CA_INDEX, n) = idx
                End If
            End If
        Next c
    Next r
    nCampuri = n
    campuri = Transpune(C1, n, CA_NR_COL)

    ' etichetele (amprenta)
    ReDim E1(1 To ET_NR_COL, 1 To 16)
    n = 0
    For r = 1 To nR
        For c = 1 To nC
            If K(r, c) = K_ETICHETA Then
                n = n + 1
                If n > UBound(E1, 2) Then
                    ReDim Preserve E1(1 To ET_NR_COL, 1 To 2 * n)
                End If
                E1(ET_RAND, n) = r
                E1(ET_COL, n) = c
                E1(ET_TEXT, n) = Trim$(CStr(V(r, c)))
            End If
        Next c
    Next r
    nEtichete = n
    etichete = Transpune(E1, n, ET_NR_COL)
End Sub

Private Function FelCelula(ByRef V As Variant, ByRef F As Variant, ByRef B As Variant, ByRef DV As Variant, _
                           ByRef G As Variant, ByRef AR As Variant, ByRef AC As Variant, _
                           ByVal r As Long, ByVal c As Long, ByVal cuBlocari As Boolean, ByVal primaCol As Long) As Long
    Dim s As String

    If Not EsteAncora(AR, AC, r, c) Then
        FelCelula = K_PARTE
    ElseIf CBool(F(r, c)) Then
        FelCelula = K_VALOARE
    ElseIf EsteGol(V(r, c)) Then
        FelCelula = K_GOL
        If cuBlocari Then
            If Not CBool(B(r, c)) Or CBool(DV(r, c)) Then FelCelula = K_INTRARE
        End If
    ElseIf CBool(DV(r, c)) Then
        FelCelula = K_VALOARE
    ElseIf VarType(V(r, c)) = vbString Then
        s = Trim$(CStr(V(r, c)))
        If cuBlocari Then
            If Not CBool(B(r, c)) Then
                FelCelula = K_VALOARE
            ElseIf NumarLitere(s) >= 2 Then
                FelCelula = K_ETICHETA
            Else
                FelCelula = K_DECOR
            End If
        Else
            ' fara celule deblocate: primul text din rand, textele cu ":" si cele ingrosate
            If NumarLitere(s) < 2 Then
                FelCelula = K_DECOR
            ElseIf c = primaCol Or Right$(s, 1) = ":" Or CBool(G(r, c)) Then
                FelCelula = K_ETICHETA
            Else
                FelCelula = K_VALOARE
            End If
        End If
    Else
        FelCelula = K_VALOARE                ' numar, data, eroare: niciodata eticheta
    End If
End Function

' Rand de cap de tabel: cel putin 3 etichete scurte, nicio valoare completata.
Private Function EsteRandAntet(ByRef V As Variant, ByRef K() As Long, ByVal nC As Long, ByVal r As Long) As Boolean
    Dim c As Long, nEt As Long, nVal As Long

    For c = 1 To nC
        If EsteCapColoana(V, K, r, c) Then nEt = nEt + 1
        If K(r, c) = K_VALOARE Then nVal = nVal + 1
    Next c
    EsteRandAntet = (nEt >= 3 And nVal = 0)
End Function

' Eticheta scurta (explicatiile lungi nu sunt capete de coloana).
Private Function EsteCapColoana(ByRef V As Variant, ByRef K() As Long, ByVal r As Long, ByVal c As Long) As Boolean
    If K(r, c) = K_ETICHETA Then EsteCapColoana = (Len(Trim$(CStr(V(r, c)))) <= LUNG_ETICHETA)
End Function

' Randurile de date de sub capul de tabel h: cele care au celulele de completat
' asezate ca primul rand (aceleasi coloane, aceleasi imbinari). Randul de total
' de dedesubt are alta asezare si nu mai intra in tabel.
Private Sub MarcheazaTabel(ByRef V As Variant, ByRef K() As Long, ByRef AR As Variant, ByRef AC As Variant, ByVal nR As Long, ByVal nC As Long, _
                           ByVal h As Long, ByRef antet() As Long, ByRef indexT() As Long, ByRef nTabel() As Long)
    Dim r As Long, n As Long, m As Long
    Dim semn As String, primul As String

    For r = h + 1 To nR
        If r - h > 20 Then Exit For
        If antet(r) <> 0 Then Exit For
        n = IntrariSubAntet(V, K, AR, AC, nC, h, r, semn)
        If n < 0 Then Exit For                 ' rand cu etichete: s-a terminat tabelul
        If m = 0 Then
            If n < 2 Then Exit For
            primul = semn
        ElseIf n < 2 Or AsemanareSemn(semn, primul) < 0.75 Then
            Exit For
        End If
        m = m + 1
        antet(r) = h
        indexT(r) = m
    Next r
    nTabel(h) = m
End Sub

' Cate coloane ale capului de tabel h au date pe randul r (-1 = randul are etichete sub cap).
' semn = coloanele in care incep celulele de completat (",4,7,8,").
Private Function IntrariSubAntet(ByRef V As Variant, ByRef K() As Long, ByRef AR As Variant, ByRef AC As Variant, ByVal nC As Long, _
                                 ByVal h As Long, ByVal r As Long, ByRef semn As String) As Long
    Dim c As Long, cc As Long, n As Long, k1 As Long
    Dim gasit As Boolean

    semn = ","
    For c = 1 To nC
        If EsteCapColoana(V, K, h, c) Then
            ' coloanele acoperite de eticheta (si zona ei imbinata)
            gasit = False
            cc = c
            Do While cc <= nC
                If cc > c Then
                    If Not (CLng(AR(h, cc)) = h And CLng(AC(h, cc)) = c) Then Exit Do
                End If
                k1 = K(CLng(AR(r, cc)), CLng(AC(r, cc)))
                If CLng(AR(r, cc)) = r Then
                    If EsteCapColoana(V, K, CLng(AR(r, cc)), CLng(AC(r, cc))) Then
                        IntrariSubAntet = -1
                        Exit Function
                    End If
                    If k1 = K_VALOARE Or k1 = K_INTRARE Then
                        gasit = True
                        If CLng(AC(r, cc)) = cc Then semn = semn & cc & ","
                    End If
                End If
                cc = cc + 1
            Loop
            If gasit Then n = n + 1
        End If
    Next c
    IntrariSubAntet = n
End Function

' Cat de asemanatoare sunt doua semnaturi de rand (0..1): comune / toate.
Private Function AsemanareSemn(ByVal a As String, ByVal b As String) As Double
    Dim parti() As String
    Dim i As Long, comune As Long, na As Long, nb As Long

    parti = Split(Mid$(a, 2), ",")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then
            na = na + 1
            If InStr(b, "," & parti(i) & ",") > 0 Then comune = comune + 1
        End If
    Next i
    parti = Split(Mid$(b, 2), ",")
    For i = LBound(parti) To UBound(parti)
        If Len(parti(i)) > 0 Then nb = nb + 1
    Next i
    If na + nb - comune > 0 Then AsemanareSemn = comune / (na + nb - comune)
End Function

' Capul de coloana din randul h care acopera coloana c.
Private Function EtichetaAntet(ByRef V As Variant, ByRef K() As Long, ByRef AR As Variant, ByRef AC As Variant, _
                               ByVal h As Long, ByVal c As Long) As String
    Dim ar1 As Long, ac1 As Long

    ar1 = CLng(AR(h, c))
    ac1 = CLng(AC(h, c))
    If ar1 = h Then
        If EsteCapColoana(V, K, ar1, ac1) Then EtichetaAntet = Trim$(CStr(V(ar1, ac1)))
    End If
End Function

' Prima eticheta din stanga, pe acelasi rand (nu trece peste alta valoare).
Private Function EtichetaRand(ByRef V As Variant, ByRef K() As Long, ByRef AR As Variant, ByRef AC As Variant, _
                              ByVal r As Long, ByVal c As Long) As String
    Dim cc As Long, ar1 As Long, ac1 As Long

    For cc = c - 1 To 1 Step -1
        ar1 = CLng(AR(r, cc))
        ac1 = CLng(AC(r, cc))
        Select Case K(ar1, ac1)
            Case K_ETICHETA
                EtichetaRand = Trim$(CStr(V(ar1, ac1)))
                Exit Function
            Case K_VALOARE, K_INTRARE
                Exit Function
        End Select
    Next cc
End Function

' Eticheta de deasupra, la cel mult 2 randuri.
Private Function EtichetaSus(ByRef V As Variant, ByRef K() As Long, ByRef AR As Variant, ByRef AC As Variant, _
                             ByVal r As Long, ByVal c As Long) As String
    Dim rr As Long, ar1 As Long, ac1 As Long

    For rr = r - 1 To r - 2 Step -1
        If rr < 1 Then Exit Function
        ar1 = CLng(AR(rr, c))
        ac1 = CLng(AC(rr, c))
        Select Case K(ar1, ac1)
            Case K_ETICHETA
                EtichetaSus = Trim$(CStr(V(ar1, ac1)))
                Exit Function
            Case K_VALOARE, K_INTRARE
                Exit Function
        End Select
    Next rr
End Function

' Numele campului din eticheta: fara ":" la sfarsit, fara {} |, pe un rand, scurt.
Public Function CurataNume(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    s = Replace(Replace(Replace(s, "{", "("), "}", ")"), "|", "/")
    s = StrangeSpatii(Trim$(s))
    Do While Len(s) > 0 And (Right$(s, 1) = ":" Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 50 Then
        s = Left$(s, 50)
        If InStrRev(s, " ") > 30 Then s = Left$(s, InStrRev(s, " ") - 1)
    End If
    CurataNume = Trim$(s)
End Function

' "G35"
Public Function Adresa(ByVal r As Long, ByVal c As Long) As String
    Adresa = LiteraColoana(c) & r
End Function

Public Function LiteraColoana(ByVal c As Long) As String
    Dim s As String

    Do While c > 0
        s = Chr$(65 + ((c - 1) Mod 26)) & s
        c = (c - 1) \ 26
    Loop
    LiteraColoana = s
End Function

' "G35" -> rand 35, coloana 7. False daca nu e o adresa.
' "L35" -> r = 35, c = 12. Doar adrese de celula adevarate (A..XFD, 1..1048576): un nume de camp
' (de ex. "Vertragsnummer") intoarce False, fara sa ajunga la numere prea mari (Overflow, v3.10).
Public Function CitesteAdresa(ByVal s As String, ByRef r As Long, ByRef c As Long) As Boolean
    Dim i As Long, ch As String, cifre As String, litere As String

    s = UCase$(Trim$(Replace(s, "$", "")))
    r = 0
    c = 0
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "A" And ch <= "Z" And Len(cifre) = 0 Then
            litere = litere & ch
            If Len(litere) > 3 Then Exit Function
        ElseIf ch >= "0" And ch <= "9" Then
            cifre = cifre & ch
            If Len(cifre) > 7 Then Exit Function
        Else
            Exit Function
        End If
    Next i
    If Len(litere) = 0 Or Len(cifre) = 0 Then Exit Function
    For i = 1 To Len(litere)
        c = c * 26 + (Asc(Mid$(litere, i, 1)) - 64)
    Next i
    r = CLng(cifre)
    If c > 16384 Or r > 1048576 Or r < 1 Then
        r = 0
        c = 0
        Exit Function
    End If
    CitesteAdresa = True
End Function

' =====================================================================
'  2b. Randuri mutate (v3.46): un tabel care creste sau scade muta tot ce e
'   sub el. O eticheta gasita in ACEEASI coloana conteaza ca la locul ei daca
'   etichetele isi pastreaza ordinea intre ele (cele de pe acelasi rand raman pe acelasi rand);
'   fiecare camp se muta cu decalajul celei mai apropiate etichete.
'   Doar la sabloanele MOBIL (randul SABLON, coloana Celula = MOBIL); celelalte
'   raman stricte: o eticheta mutata = varianta (oprire inainte de SAP).
' =====================================================================
' dec(i) = cu cate randuri s-a mutat eticheta i (0 = la locul ei; DEC_LIPSA = negasita in coloana ei).
' True = toate gasite si ordinea pastrata.
Public Function DecalajeEtichete(ByRef V As Variant, ByVal nR As Long, ByVal nC As Long, _
                                 ByRef et As Variant, ByVal nEt As Long, ByRef dec() As Long) As Boolean
    Dim i As Long, j As Long, r As Long, c As Long, d As Long, ri As Long, rj As Long
    Dim normal As String
    Dim gasit As Boolean

    DecalajeEtichete = False
    If nEt = 0 Then Exit Function
    ReDim dec(1 To nEt)
    gasit = True
    For i = 1 To nEt
        r = CLng(et(i, ET_RAND))
        c = CLng(et(i, ET_COL))
        normal = NormalizeazaText(CStr(et(i, ET_TEXT)))
        dec(i) = DEC_LIPSA
        If c >= 1 And c <= nC And Len(normal) > 0 Then
            For d = 0 To nR
                If r - d >= 1 And r - d <= nR Then
                    If TextCelula(V, r - d, c) = normal Then dec(i) = -d: Exit For
                End If
                If d > 0 And r + d >= 1 And r + d <= nR Then
                    If TextCelula(V, r + d, c) = normal Then dec(i) = d: Exit For
                End If
                If r - d < 1 And r + d > nR Then Exit For
            Next d
        End If
        If dec(i) = DEC_LIPSA Then gasit = False
    Next i
    If Not gasit Then Exit Function
    For i = 1 To nEt                            ' ordinea pastrata: randurile gasite in aceeasi ordine ca cele invatate
        For j = 1 To nEt
            ri = CLng(et(i, ET_RAND))
            rj = CLng(et(j, ET_RAND))
            If ri < rj And ri + dec(i) >= rj + dec(j) Then Exit Function
            If ri = rj And dec(i) <> dec(j) Then Exit Function
        Next j
    Next i
    DecalajeEtichete = True
End Function

' Decalajul unui camp de pe randul invatat "rand": al celei mai apropiate etichete gasite (la egalitate, cea de deasupra).
Public Function DecalajCamp(ByVal rand As Long, ByRef et As Variant, ByVal nEt As Long, ByRef dec() As Long) As Long
    Dim i As Long, dist As Long, best As Long, rEt As Long, rBest As Long

    DecalajCamp = 0
    best = -1
    For i = 1 To nEt
        If dec(i) <> DEC_LIPSA Then
            rEt = CLng(et(i, ET_RAND))
            dist = Abs(rand - rEt)
            If best < 0 Or dist < best Or (dist = best And rEt <= rand And rBest > rand) Then
                best = dist
                rBest = rEt
                DecalajCamp = dec(i)
            End If
        End If
    Next i
End Function

' Randurile de material din tabelul manual PT, in ordinea din formular.
Public Function RanduriMaterialePt(ByRef v As Variant, ByVal primul As Long, ByVal ultim As Long) As Collection
    Dim r As Long, c As Variant, val As Variant, completat As Boolean
    Dim pozitii As New Collection

    For r = primul To ultim
        completat = False
        For Each c In Array(4, 7, 8, 13) ' Material, cantitate, pret, descriere
            val = v(r, c)
            If IsError(val) Then
                completat = True
            ElseIf MarcajGolPt(val) Then
                ' Un rand rezervat poate avea o liniuta in loc de material.
            ElseIf (c = 7 Or c = 8) And IsNumeric(val) Then
                If CDbl(val) <> 0 Then completat = True
            ElseIf Len(TextAfisat(val, "")) > 0 Then
                completat = True
            End If
        Next c
        If completat Then pozitii.Add r
    Next r
    Set RanduriMaterialePt = pozitii
End Function

Public Function MarcajGolPt(ByVal valoare As Variant) As Boolean
    If VarType(valoare) <> vbString Then Exit Function
    Select Case NormalizeazaText(CStr(valoare))
        Case "-", ChrW$(8211), ChrW$(8212)
            MarcajGolPt = True
    End Select
End Function

Public Function EsteVanzarePt(ByVal valoare As Variant, ByVal text As String) As Boolean
    EsteVanzarePt = (NormalizeazaText(TextAfisat(valoare, text)) = "zla8 san")
End Function

' v3.95 (nota utilizatorului din 01.12.2026): la ZLA3 cu SRD si la ZLA7 cu SSU (exact aceste combinatii) SAP nu
' cere centru de cost: blocul Centru cost din antet se sare si J35 nu se mai cere inainte de SAP.
' v4.11 (utilizatorul, 02.12.2026): la fel ZLA7 cu SWP (tichetele cu J35 = Profit Center P01600 se opreau inainte de SAP).
Public Function FaraCentruCombinatiePt(ByVal valoare As Variant, ByVal text As String) As Boolean
    Select Case NormalizeazaText(TextAfisat(valoare, text))
        Case "zla3 srd", "zla7 ssu", "zla7 swp"
            FaraCentruCombinatiePt = True
    End Select
End Function

' v4.11 (utilizatorul, 02.12.2026): la ZLA7 cu SWP (exact aceasta combinatie) Purch. Order No. primeste, in locul
' PO-ului, referinta din "Vertragliche Grundlage der Verrechnung" (Vertragsnummer, H75), de ex. 'L-100001.
Public Function ReferintaInLocDePoPt(ByVal valoare As Variant, ByVal text As String) As Boolean
    ReferintaInLocDePoPt = (NormalizeazaText(TextAfisat(valoare, text)) = "zla7 swp")
End Function

' v4.11: REFERINTA_PT, referinta din H75 pentru Purch. Order No.: pe un rand (randurile noi si tab-urile devin
' spatii), fara apostroful sau ghilimelele din fata ("'L-100001" -> "L-100001", ca la "PurchaseOrderNr.'..."),
' cel mult REFERINTA_PT_MAX caractere (cu campul plin, SAP sare singur in campul urmator). Gol -> "".
Public Function ReferintaPt(ByVal s As String) As String
    Dim t As String

    t = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    t = Trim$(StrangeSpatii(t))
    Do While Len(t) > 0
        If InStr("'`""" & ChrW$(8216) & ChrW$(8217) & ChrW$(8220) & ChrW$(8222) & ChrW$(180), Left$(t, 1)) = 0 Then Exit Do
        t = LTrim$(Mid$(t, 2))
    Loop
    ReferintaPt = RTrim$(Left$(t, REFERINTA_PT_MAX))
End Function

' v4.06 (tichetul din 02.12.2026, cerinta utilizatorului): la ZLA3 cu SRD (exact aceasta combinatie) SAP pune singur
' SCB Ind. (549) si Reason for Pmnt ("Research and development"), care atunci nu mai e camp de scris. Robotul nu scrie
' SCB Ind.: blocul SCB se sare si Conditions il deschide blocul Fara SCB. (Cu Reason for Pmnt doar afisat, dupa SCB
' Ind. SAP sare in Bewilligungsort, iar tastele de intoarcere numarate din SCB Ind. ajungeau in alt loc.)
' v4.07 (cerinta utilizatorului din 02.12.2026): clientul 763144 cu ZLA3 / SGK nu are SCB Ind.; robotul nu-l scrie nici
' cand formularul are LZB-Kennzeichen. Clientul = Sold-To (cifrele, fara zerourile din fata).
' v4.08 (tichetul AFC0008280 din 02.12.2026, clientul 768064 cu ZLA3 / SGK): SCB Ind. e gri in SAP si la alti
' clienti. Formularul spune de ce: LZB-Kennzeichen "(1) nur notwendig fuer Verrechnung ausserhalb Deutschlands" (doar
' pentru facturarea in afara Germaniei). Cand Kundesitz (G12) e Inland / Domestic, robotul nu scrie SCB Ind.
Public Function FaraScbCombinatiePt(ByVal valoare As Variant, ByVal text As String, ByVal client As String, _
                                    ByVal kundesitz As String) As Boolean
    FaraScbCombinatiePt = (Len(MotivFaraScbPt(valoare, text, client, kundesitz)) > 0)
End Function

' De ce robotul nu scrie SCB Ind. (pentru Log); "" = il scrie, daca formularul are un cod de 3 cifre.
' Un client nou fara SCB (desi Kundesitz spune Ausland): un Case aici (combinatia) cu numarul clientului.
Public Function MotivFaraScbPt(ByVal valoare As Variant, ByVal text As String, ByVal client As String, _
                               ByVal kundesitz As String) As String
    Dim comb As String

    comb = NormalizeazaText(TextAfisat(valoare, text))
    If comb = "zla3 srd" Then
        MotivFaraScbPt = "ZLA3 / SRD, SAP pune singur SCB Ind."
    ElseIf KundesitzInland(kundesitz) Then
        MotivFaraScbPt = "client din Germania (Kundesitz: " & Left$(Trim$(kundesitz), 40) & "), SCB Ind. e doar pentru facturarea in afara Germaniei"
    ElseIf comb = "zla3 sgk" And ClientCifre(client) = "763144" Then
        MotivFaraScbPt = "clientul 763144 cu ZLA3 / SGK nu are SCB Ind."
    End If
End Function

' v4.08: Kundesitz (Inland/Ausland) din formular (G12): "Inland", "Domestic (within DE)" -> True; "Ausland", "Abroad",
' gol sau alt text -> False.
Public Function KundesitzInland(ByVal s As String) As Boolean
    Dim t As String

    t = NormalizeazaText(s)
    If Len(t) = 0 Then Exit Function
    If InStr(t, "ausland") > 0 Or InStr(t, "abroad") > 0 Or InStr(t, "foreign") > 0 Or InStr(t, "outside") > 0 _
       Or InStr(t, "ausserhalb") > 0 Or InStr(t, "au" & ChrW$(223) & "erhalb") > 0 Then Exit Function
    KundesitzInland = (InStr(t, "inland") > 0 Or InStr(t, "domestic") > 0 Or InStr(t, "within") > 0 _
                       Or InStr(t, "innerhalb") > 0)
End Function

' Numarul clientului doar cu cifre si fara zerourile din fata ("0000763144" -> "763144"; "Firma (763144)" -> "763144").
Public Function ClientCifre(ByVal client As String) As String
    Dim s As String

    s = CelMaiLungNumar(client)
    Do While Left$(s, 1) = "0"
        s = Mid$(s, 2)
    Loop
    ClientCifre = s
End Function

' v4.06: SCB_PT = codul de 3 cifre din LZB-Kennzeichen (ca COD:3), dar nimic cand faraScb (MotivFaraScbPt);
' FARA_SCB_PT (invers) = "DA" cand blocul SCB nu ruleaza (fara cod sau faraScb), pentru blocul Fara SCB.
Public Function ScbPt(ByVal faraScb As Boolean, ByVal valoare As Variant, ByVal text As String, ByVal invers As Boolean) As String
    Dim cod As String

    If Not faraScb Then cod = CodCifre(TextAfisat(valoare, text), 3)
    If invers Then
        If Len(cod) = 0 Then ScbPt = "DA"
    Else
        ScbPt = cod
    End If
End Function

' v3.95: avertismentul pentru un formular PT fara PO (nici in Vertragsnummer, nici in Empfaenger CO-Objekt), cand
' comanda nu e ZLA8 / SAN. Da sau niciun clic in `secunde` = Purch. Order No. ramane gol; Nu = oprire inainte de SAP.
Public Function MesajPoLipsaPt(ByVal combinatie As String, ByVal problema As String, ByVal secunde As Long) As String
    Dim s As String

    s = "Formularul nu are PO"
    If Len(Trim$(combinatie)) > 0 Then s = s & " (" & Trim$(combinatie) & ")"
    s = s & "."
    If Len(Trim$(problema)) > 0 Then s = s & vbCrLf & Trim$(problema)
    MesajPoLipsaPt = s & vbCrLf & vbCrLf & _
                     "Se poate factura si fara PO: Purch. Order No. ramane gol." & vbCrLf & _
                     "Da = continui fara PO.  Nu = opresc tichetul inainte de SAP." & vbCrLf & vbCrLf & _
                     "Daca nu apesi nimic in " & secunde & " s, robotul continua fara PO."
End Function

' La ZLA8 / SAN, centrul de cost apare ca numar in textul facturii.
Public Function CentruCostPt(ByVal vanzare As Boolean, ByVal valoare As Variant, ByVal text As String, _
                             Optional ByVal inFactura As Boolean = False, Optional ByVal textAnterior As String = "") As String
    If vanzare <> inFactura Then Exit Function
    If inFactura Then
        CentruCostPt = RandNouDacaLipseste(textAnterior, valoare, text)
    Else
        CentruCostPt = TextAfisat(valoare, text)
    End If
End Function

' v3.73: centrul din J35 nu e un centru de cost (gol, sau Profit Center: eticheta din I35 "Profit Center"
' ori valoarea P + cifre, de ex. P00614). Combinatiile care cer centru de cost (toate, in afara de ZLA8 / SAN)
' nu pot merge in SAP fara el: tichetul se sare inainte de SAP.
Public Function FaraCentruCostPt(ByVal valoare As Variant, ByVal text As String, ByVal tip As String) As Boolean
    Dim t As String

    t = UCase$(Replace(TextAfisat(valoare, text), " ", ""))
    If Len(t) = 0 Then
        FaraCentruCostPt = True
    ElseIf InStr(NormalizeazaText(tip), "profit") > 0 Then
        FaraCentruCostPt = True
    ElseIf Len(t) > 1 And Left$(t, 1) = "P" Then
        FaraCentruCostPt = DoarCifreSL(Mid$(t, 2))
    End If
End Function

Private Function DoarCifreSL(ByVal s As String) As Boolean
    Dim i As Long

    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    DoarCifreSL = True
End Function

' v3.74: la ZLA8 / SAN, tot textul din Vertragsnummer (H75) intra in textul facturii, pe un rand nou, de ex.
' "PurchaseOrderNr.'8380000001; Anlagenverkaufsantrags Workflow (Ticket CS1000001); Beispielmaschine".
' Ca la celelalte campuri (TextAfisat), randurile din celula se unesc cu un spatiu; spatiile duble dispar.
' Deja in textul de dinainte din acelasi pas, sau gol: "".
Public Function TextVanzarePt(ByVal textAnterior As String, ByVal valoare As Variant, ByVal text As String) As String
    Dim s As String

    s = Trim$(StrangeSpatii(TextSimplu(valoare, text)))
    If Len(s) = 0 Then Exit Function
    TextVanzarePt = RandNouDacaLipseste(textAnterior, s, s)
End Function

' v3.74: PO-ul unei vanzari PT (ZLA8 / SAN) din Vertragsnummer: "PO..." (ca DOAR_PO) sau o eticheta
' "Purchase Order..." / "PurchaseOrderNr." / "Bestellnummer" urmata, in aceeasi bucata (pana la ";" sau
' rand nou), de un numar de cel putin 5 cifre. Un numar lipit de "CS" (tichetul) nu e PO. Altfel "".
Public Function PoVanzarePt(ByVal s As String) As String
    Dim u As String, bucata As String
    Dim p As Long, k As Long, q As Long
    Dim etichete As Variant

    PoVanzarePt = NumarPO(s)
    If Len(PoVanzarePt) > 0 Then Exit Function
    u = UCase$(s)
    etichete = Array("PURCHASE", "BESTELL")
    For k = LBound(etichete) To UBound(etichete)
        p = InStr(1, u, etichete(k), vbBinaryCompare)
        If p > 0 Then
            bucata = Mid$(s, p)
            For q = 1 To Len(bucata)
                If InStr(";" & vbCr & vbLf, Mid$(bucata, q, 1)) > 0 Then
                    bucata = Left$(bucata, q - 1)
                    Exit For
                End If
            Next q
            PoVanzarePt = PrimulNumarFaraCs(bucata, 5)
            If Len(PoVanzarePt) > 0 Then Exit Function
        End If
    Next k
End Function

' Primul sir de cel putin minCifre cifre care nu e lipit de "CS" in fata.
Private Function PrimulNumarFaraCs(ByVal s As String, ByVal minCifre As Long) As String
    Dim i As Long, inceput As Long
    Dim ch As String, cur As String

    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = ""
        If Len(ch) = 1 And ch >= "0" And ch <= "9" Then
            If Len(cur) = 0 Then inceput = i
            cur = cur & ch
        Else
            If Len(cur) >= minCifre Then
                If inceput < 3 Then
                    PrimulNumarFaraCs = cur
                    Exit Function
                ElseIf UCase$(Mid$(s, inceput - 2, 2)) <> "CS" Then
                    PrimulNumarFaraCs = cur
                    Exit Function
                End If
            End If
            cur = ""
        End If
    Next i
End Function

' v3.74: tichetul CS din Vertragsnummer: "Ticket CS1000001", "TicketCS1000001", "CS-1000001" -> "CS1000001"
' (cel putin 5 cifre). "CS" lipit la sfarsitul altui cuvant nu e tichet, in afara de "Ticket". Altfel "".
Public Function TichetCsPt(ByVal s As String) As String
    Dim u As String, nr As String, ch As String
    Dim p As Long, q As Long
    Dim inceputBun As Boolean

    u = UCase$(s)
    p = InStr(1, u, "CS", vbBinaryCompare)
    Do While p > 0
        If p = 1 Then
            inceputBun = True
        ElseIf Not EsteLitera(Mid$(u, p - 1, 1)) Then
            inceputBun = True
        ElseIf p >= 7 Then
            inceputBun = (Mid$(u, p - 6, 6) = "TICKET")
        Else
            inceputBun = False
        End If
        If inceputBun Then
            q = p + 2
            Do While q <= Len(u)
                If InStr(" -:#.", Mid$(u, q, 1)) = 0 Then Exit Do
                q = q + 1
            Loop
            nr = ""
            Do While q <= Len(u)
                ch = Mid$(u, q, 1)
                If ch < "0" Or ch > "9" Then Exit Do
                nr = nr & ch
                q = q + 1
            Loop
            If Len(nr) >= 5 Then
                TichetCsPt = "CS" & nr
                Exit Function
            End If
        End If
        If p + 2 > Len(u) Then Exit Do
        p = InStr(p + 2, u, "CS", vbBinaryCompare)
    Loop
End Function

' v3.74: ce lipseste din Vertragsnummer la o vanzare ZLA8 / SAN (PO-ul si tichetul CS trebuie sa fie pe
' document): "PO-ul", "tichetul CS", "PO-ul si tichetul CS" sau "" cand are ambele.
Public Function LipsaReferinteVanzarePt(ByVal s As String) As String
    Dim faraPo As Boolean, faraCs As Boolean

    faraPo = (Len(PoVanzarePt(s)) = 0)
    faraCs = (Len(TichetCsPt(s)) = 0)
    If faraPo And faraCs Then
        LipsaReferinteVanzarePt = "PO-ul si tichetul CS"
    ElseIf faraPo Then
        LipsaReferinteVanzarePt = "PO-ul"
    ElseIf faraCs Then
        LipsaReferinteVanzarePt = "tichetul CS"
    End If
End Function

Private Function TextCelula(ByRef V As Variant, ByVal r As Long, ByVal c As Long) As String
    If VarType(V(r, c)) = vbString Then TextCelula = NormalizeazaText(CStr(V(r, c)))
End Function

' =====================================================================
'  2. Recunoasterea: acelasi format ca sablonul?
'   V          valorile foii candidate (de la A1)
'   et, nEt    etichetele sablonului (ET_*)
'   intoarce   REC_DA, REC_VARIANTA sau REC_NU; diferente = primele cateva
' =====================================================================
Public Function ComparaEtichete(ByRef V As Variant, ByVal nR As Long, ByVal nC As Long, _
                                ByRef et As Variant, ByVal nEt As Long, _
                                ByRef nPeLoc As Long, ByRef nMutate As Long, ByRef diferente As String, _
                                Optional ByVal randuriMobile As Boolean = False) As String
    Dim N() As String
    Dim i As Long, r As Long, c As Long, gr As Long, gc As Long
    Dim text As String, normal As String, acolo As String
    Dim scurte As Long, scurteGresite As Long, lungi As Long, lungiGresite As Long
    Dim nDif As Long
    Dim dec() As Long, mutateInOrdine As Boolean

    nPeLoc = 0
    nMutate = 0
    diferente = ""
    If nEt = 0 Then
        ComparaEtichete = REC_NU
        Exit Function
    End If

    ' textele foii, normalizate o singura data
    ReDim N(1 To IIf(nR > 0, nR, 1), 1 To IIf(nC > 0, nC, 1))
    For r = 1 To nR
        For c = 1 To nC
            If VarType(V(r, c)) = vbString Then N(r, c) = NormalizeazaText(CStr(V(r, c)))
        Next c
    Next r

    If randuriMobile Then mutateInOrdine = DecalajeEtichete(V, nR, nC, et, nEt, dec)   ' sablon MOBIL (v3.46)
    For i = 1 To nEt
        r = CLng(et(i, ET_RAND))
        c = CLng(et(i, ET_COL))
        text = CStr(et(i, ET_TEXT))
        normal = NormalizeazaText(text)
        acolo = ""
        If r >= 1 And r <= nR And c >= 1 And c <= nC Then acolo = N(r, c)
        If Len(text) > LUNG_ETICHETA Then lungi = lungi + 1 Else scurte = scurte + 1

        If acolo = normal Or mutateInOrdine Then
            nPeLoc = nPeLoc + 1
        Else
            If Len(text) > LUNG_ETICHETA Then lungiGresite = lungiGresite + 1 Else scurteGresite = scurteGresite + 1
            If CautaText(N, nR, nC, normal, gr, gc) Then nMutate = nMutate + 1
            If nDif < 6 Then
                nDif = nDif + 1
                If gr > 0 Then
                    AdaugaDif diferente, Adresa(r, c) & ": '" & Scurt(text) & "' e acum la " & Adresa(gr, gc)
                ElseIf r <= nR And c <= nC And Len(acolo) > 0 Then
                    AdaugaDif diferente, Adresa(r, c) & ": '" & Scurt(CStr(V(r, c))) & "' in loc de '" & Scurt(text) & "'"
                Else
                    AdaugaDif diferente, Adresa(r, c) & ": lipseste '" & Scurt(text) & "'"
                End If
            ElseIf nDif = 6 Then
                nDif = nDif + 1
                AdaugaDif diferente, "..."
            End If
        End If
    Next i

    If scurteGresite = 0 And lungiGresite * 2 <= lungi Then
        ComparaEtichete = REC_DA
    ElseIf (nPeLoc + nMutate) >= PRAG_VARIANTA * nEt Then
        ComparaEtichete = REC_VARIANTA
    Else
        ComparaEtichete = REC_NU
    End If
End Function

Private Function CautaText(ByRef N() As String, ByVal nR As Long, ByVal nC As Long, ByVal normal As String, _
                           ByRef gr As Long, ByRef gc As Long) As Boolean
    Dim r As Long, c As Long

    gr = 0
    gc = 0
    If Len(normal) = 0 Then Exit Function
    For r = 1 To nR
        For c = 1 To nC
            If N(r, c) = normal Then
                gr = r
                gc = c
                CautaText = True
                Exit Function
            End If
        Next c
    Next r
End Function

Private Sub AdaugaDif(ByRef s As String, ByVal t As String)
    If Len(s) > 0 Then s = s & "; "
    s = s & t
End Sub

Private Function Scurt(ByVal s As String) As String
    s = StrangeSpatii(Trim$(Replace(Replace(s, vbCr, " "), vbLf, " ")))
    If Len(s) > 40 Then s = Left$(s, 37) & "..."
    Scurt = s
End Function

' Pentru comparatii: fara spatii la capete si duble, litere mici.
Public Function NormalizeazaText(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    NormalizeazaText = LCase$(StrangeSpatii(Trim$(s)))
End Function

' =====================================================================
'  3. Valoarea unui camp, asa cum se scrie in SAP
'   forma ""                 textul afisat in Excel
'   numere                   "0"  "0,00"  "0.00"  "0,##"  "#.##0,00"  "#,##0.00" ...
'   date                     "dd.mm.yyyy"  "dd.mm.yy"  "yyyymmdd"  "mm/dd/yyyy" ...
'   texte                    PARANTEZE (din ultima paranteza), FARA_PARANTEZE,
'                            PRIMUL (primul cuvant), CIFRE (cel mai lung numar),
'                            STANGA:n (primele n caractere),
'                            FARA_PO (fara "PO" in fata: "PO 12345678" -> "12345678";
'                            un numar ramane numar, fara separatori; un text fara nicio
'                            cifra, de ex. eticheta "Kostenstelle", nu e PO -> ""),
'                            DOAR_PO (doar un text care incepe cu PO: "PO8700000001" ->
'                            "8700000001"; alt text, de ex. "Verrechnungsmodel PT-DC" -> ""),
'                            INLOCUIESTE:ZLAW=ZLA3;S30=SGK (valoarea egala cu cea din
'                            stanga devine cea din dreapta; alta valoare ramane la fel)
'                            LIPSA ("DA" cand campul e gol, altfel nimic: un bloc DACA care
'                            ruleaza doar cand valoarea lipseste, de ex. fara SCB)
'                            COD:3 (primul cuvant, doar daca are exact 3 cifre; altfel nimic)
'                            FARA_COD:3 ("DA" cand nu e un cod de 3 cifre, de ex. "Empty")
'                            SCB_PT / FARA_SCB_PT (v4.06): ca COD:3 / FARA_COD:3, dar la ZLA3 / SRD
'                            (Sabloane) SCB_PT e gol si FARA_SCB_PT e "DA": SAP pune singur SCB Ind.
'   pe rand nou              RAND_NOU_DACA_LIPSESTE: valoarea pe un rand nou, doar daca
'                            nu apare deja in textul de dinainte din acelasi pas
'                            (vezi RandNouDacaLipseste; singura, aici, intoarce randul nou)
'                            RAND_NOU_PO: "PO <numar>" pe un rand nou, doar daca valoarea e
'                            un PO (ca DOAR_PO) si numarul nu apare deja in textul de dinainte
'                            (vezi RandNouPO); altfel nimic - nu opreste robotul
'                            PO_VANZARE_PT (v3.74): PO-ul ca PoVanzarePt ("PO...", "PurchaseOrderNr.'...");
'                            in pasi doar la ZLA8 / SAN (Sabloane), altfel varianta urmatoare
'                            RAND_NOU_PO_PT (v3.74, Sabloane): la ZLA8 / SAN tot textul campului
'                            pe rand nou (vezi TextVanzarePt), altfel ca RAND_NOU_PO
' =====================================================================
Public Function FormateazaCamp(ByVal valoare As Variant, ByVal text As String, ByVal forma As String) As String
    Dim f As String, s As String
    Dim x As Double

    f = Trim$(forma)
    If Len(f) = 0 Then
        FormateazaCamp = TextAfisat(valoare, text)
        Exit Function
    End If

    Select Case UCase$(f)
        Case "PARANTEZE"
            FormateazaCamp = DinParanteze(TextAfisat(valoare, text))
            Exit Function
        Case "FARA_PARANTEZE"
            FormateazaCamp = FaraParanteze(TextAfisat(valoare, text))
            Exit Function
        Case "PRIMUL"
            FormateazaCamp = PrimulCuvant(TextAfisat(valoare, text))
            Exit Function
        Case "CIFRE"
            FormateazaCamp = CelMaiLungNumar(TextAfisat(valoare, text))
            Exit Function
        Case "FARA_PO"
            If EsteNumar(valoare, x) Then
                FormateazaCamp = NumarFormat(x, "0,##")
            Else
                s = FaraPrefixPO(TextAfisat(valoare, text))
                If AreCifra(s) Then FormateazaCamp = s
            End If
            Exit Function
        Case "DOAR_PO"
            FormateazaCamp = NumarPO(TextAfisat(valoare, text))
            Exit Function
        Case "PO_OPTIONAL_PT"
            Exit Function
        Case "REFERINTA_PT"
            ' v4.11: referinta din H75 in Purch. Order No. (Sabloane o da doar la ZLA7 / SWP)
            FormateazaCamp = ReferintaPt(TextAfisat(valoare, text))
            Exit Function
        Case "PO_VANZARE_PT"
            ' v3.74: PO-ul unei vanzari ZLA8 / SAN, si cu "PurchaseOrderNr." (Sabloane verifica ZLA8 / SAN)
            FormateazaCamp = PoVanzarePt(TextAfisat(valoare, text))
            Exit Function
        Case "SCB_PT"
            ' v4.06: ca COD:3; Sabloane da gol la ZLA3 / SRD (FaraScbCombinatiePt)
            FormateazaCamp = ScbPt(False, valoare, text, False)
            Exit Function
        Case "FARA_SCB_PT"
            FormateazaCamp = ScbPt(False, valoare, text, True)
            Exit Function
        Case "LIPSA"
            ' pentru DACA: "DA" doar cand campul e gol (blocul ruleaza doar fara valoarea aceea)
            If Len(Trim$(TextAfisat(valoare, text))) = 0 Then FormateazaCamp = "DA"
            Exit Function
        Case "RAND_NOU_DACA_LIPSESTE"
            s = TextSimplu(valoare, text)
            If Len(s) > 0 Then FormateazaCamp = vbCrLf & s
            Exit Function
        Case "RAND_NOU_PO"
            s = NumarPO(TextAfisat(valoare, text))
            If Len(s) > 0 Then FormateazaCamp = vbCrLf & "PO " & s
            Exit Function
    End Select
    If UCase$(Left$(f, 7)) = "STANGA:" Then
        s = TextAfisat(valoare, text)
        FormateazaCamp = Left$(s, CLng(Val(Mid$(f, 8))))
        Exit Function
    End If
    If UCase$(Left$(f, 12)) = "INLOCUIESTE:" Then
        FormateazaCamp = InlocuiesteValoare(TextAfisat(valoare, text), Mid$(f, 13))
        Exit Function
    End If
    If UCase$(Left$(f, 4)) = "COD:" Then
        FormateazaCamp = CodCifre(TextAfisat(valoare, text), CLng(Val(Mid$(f, 5))))
        Exit Function
    End If
    If UCase$(Left$(f, 9)) = "FARA_COD:" Then
        If Len(CodCifre(TextAfisat(valoare, text), CLng(Val(Mid$(f, 10))))) = 0 Then FormateazaCamp = "DA"
        Exit Function
    End If

    If EsteDataValoare(valoare) Then
        FormateazaCamp = DataFormat(CDate(valoare), f)
        Exit Function
    End If
    If EsteNumar(valoare, x) Then
        FormateazaCamp = NumarFormat(x, f)
        Exit Function
    End If
    ' text cu cifre (de ex. '82885'): formatul de numar nu se aplica
    FormateazaCamp = TextAfisat(valoare, text)
End Function

' Toate felurile in care valoarea poate aparea tastata (forma, textul, prioritatea).
' Prioritate mica = potrivire mai sigura.
Public Sub VarianteCamp(ByVal valoare As Variant, ByVal text As String, _
                        ByRef forme() As String, ByRef texte() As String, ByRef prio() As Long, ByRef n As Long)
    Dim x As Double
    Dim f As Variant, lista As Variant
    Dim s As String

    n = 0
    ReDim forme(1 To 24)
    ReDim texte(1 To 24)
    ReDim prio(1 To 24)

    ' numere si date: intai formele fixe (textul afisat depinde de formatul celulei si de Windows)
    If Not EsteDataValoare(valoare) And Not EsteNumar(valoare, x) Then
        AdaugaVarianta forme, texte, prio, n, "", FormateazaCamp(valoare, text, ""), 1
    End If
    If EsteDataValoare(valoare) Then
        lista = Array("dd.mm.yyyy", "dd.mm.yy", "ddmmyyyy", "yyyymmdd", "dd/mm/yyyy", "mm/dd/yyyy", "yyyy-mm-dd", "d.m.yyyy")
        For Each f In lista
            AdaugaVarianta forme, texte, prio, n, CStr(f), FormateazaCamp(valoare, text, CStr(f)), 1
        Next f
        AdaugaVarianta forme, texte, prio, n, "", FormateazaCamp(valoare, text, ""), 1
    ElseIf EsteNumar(valoare, x) Then
        ' intregii cu zecimale "doar cate trebuie": 1 -> "1", dar 2,5 ramane "2,5" (nu se rotunjeste)
        If x = Int(x) Then
            lista = Array("0,##", "#.##0,##", "#,##0.##", "0,00", "0.00")
        Else
            lista = Array("0,##", "0.##", "0,00", "0.00", "#.##0,00", "#,##0.00", "0,000", "0.000", "#.##0,##", "#,##0.##")
        End If
        For Each f In lista
            AdaugaVarianta forme, texte, prio, n, CStr(f), FormateazaCamp(valoare, text, CStr(f)), 1
        Next f
        AdaugaVarianta forme, texte, prio, n, "", FormateazaCamp(valoare, text, ""), 1
    Else
        s = TextAfisat(valoare, text)
        If InStr(s, "(") > 0 Then
            AdaugaVarianta forme, texte, prio, n, "PARANTEZE", FormateazaCamp(valoare, text, "PARANTEZE"), 3
            AdaugaVarianta forme, texte, prio, n, "FARA_PARANTEZE", FormateazaCamp(valoare, text, "FARA_PARANTEZE"), 3
        End If
        If InStr(Trim$(s), " ") > 0 Then
            AdaugaVarianta forme, texte, prio, n, "PRIMUL", FormateazaCamp(valoare, text, "PRIMUL"), 4
        End If
        If Len(CelMaiLungNumar(s)) > 0 And CelMaiLungNumar(s) <> Trim$(s) Then
            AdaugaVarianta forme, texte, prio, n, "CIFRE", FormateazaCamp(valoare, text, "CIFRE"), 4
        End If
    End If
End Sub

Private Sub AdaugaVarianta(ByRef forme() As String, ByRef texte() As String, ByRef prio() As Long, ByRef n As Long, _
                           ByVal forma As String, ByVal text As String, ByVal p As Long)
    Dim i As Long, normal As String

    normal = NormalizeazaText(text)
    If Len(normal) = 0 Then Exit Sub
    For i = 1 To n
        If NormalizeazaText(texte(i)) = normal Then Exit Sub
    Next i
    n = n + 1
    If n > UBound(forme) Then
        ReDim Preserve forme(1 To 2 * n)
        ReDim Preserve texte(1 To 2 * n)
        ReDim Preserve prio(1 To 2 * n)
    End If
    forme(n) = forma
    texte(n) = text
    prio(n) = p
End Sub

' Textul tastat in SAP este valoarea campului (intr-o forma)? Intoarce prioritatea
' (0 = nu) si forma. Textele lungi pot fi tastate doar la inceput (STANGA:n).
Public Function PotrivesteCamp(ByVal tastat As String, ByVal valoare As Variant, ByVal text As String, _
                               ByRef forma As String) As Long
    Dim forme() As String, texte() As String, prio() As Long
    Dim n As Long, i As Long
    Dim t As String, s As String

    forma = ""
    t = NormalizeazaText(tastat)
    If Len(t) = 0 Then Exit Function
    VarianteCamp valoare, text, forme, texte, prio, n
    For i = 1 To n
        If NormalizeazaText(texte(i)) = t Then
            forma = forme(i)
            PotrivesteCamp = prio(i)
            Exit Function
        End If
    Next i
    ' doar inceputul unui text lung (campul din SAP e mai scurt)
    s = NormalizeazaText(TextAfisat(valoare, text))
    If Len(t) >= 8 And Len(s) > Len(t) And Not EsteDataValoare(valoare) Then
        If Left$(s, Len(t)) = t Then
            forma = "STANGA:" & Len(Trim$(tastat))
            PotrivesteCamp = 5
        End If
    End If
End Function

' Textul afisat in Excel; daca lipseste (sau e ####), valoarea scrisa simplu.
Public Function TextAfisat(ByVal valoare As Variant, ByVal text As String) As String
    Dim t As String, x As Double

    t = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
    If Len(t) > 0 And Len(Replace(t, "#", "")) > 0 Then
        TextAfisat = t
    ElseIf IsError(valoare) Or IsEmpty(valoare) Or IsNull(valoare) Then
        TextAfisat = ""
    ElseIf EsteDataValoare(valoare) Then
        TextAfisat = DataFormat(CDate(valoare), "dd.mm.yyyy")
    ElseIf EsteNumar(valoare, x) Then
        TextAfisat = NumarFormat(x, IIf(x = Int(x), "0", "0,##"))
    Else
        TextAfisat = Trim$(Replace(Replace(CStr(valoare), vbCr, " "), vbLf, " "))
    End If
End Function

Public Function EsteDataValoare(ByVal v As Variant) As Boolean
    EsteDataValoare = (VarType(v) = vbDate)
End Function

' Numar adevarat (nu text cu cifre, nu data).
Public Function EsteNumar(ByVal v As Variant, ByRef x As Double) As Boolean
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            x = CDbl(v)
            EsteNumar = True
    End Select
End Function

' "0", "0,00", "0.##", "#.##0,00", "#,##0.00" ...
'   inceputul "#.##0" = cu separator de mii (aici "."); dupa partea intreaga vine
'   separatorul zecimal si zecimalele: 0 = fixe, # = doar cate trebuie.
Public Function NumarFormat(ByVal x As Double, ByVal forma As String) As String
    Dim sepZec As String, sepMii As String, rest As String
    Dim zecimale As Long, natural As Boolean
    Dim i As Long, k As Long
    Dim parteZec As String, intreg As String, s As String, semn As String
    Dim fr As Double, scara As Double, frN As Double, intD As Double

    If Left$(forma, 1) = "#" Then
        sepMii = Mid$(forma, 2, 1)
        rest = Mid$(forma, 6)
    Else
        rest = Mid$(forma, 2)
    End If
    If Len(rest) > 0 Then
        sepZec = Left$(rest, 1)
        parteZec = Mid$(rest, 2)
        zecimale = Len(parteZec)
        natural = (InStr(parteZec, "#") > 0)
    End If

    If x < 0 Then
        semn = "-"
        x = -x
    End If
    scara = 10 ^ zecimale
    intD = Int(x)
    fr = x - intD
    frN = Int(fr * scara + 0.5)
    If frN >= scara Then
        intD = intD + 1
        frN = frN - scara
    End If
    intreg = Format$(intD, "0")
    If Len(sepMii) > 0 Then
        s = ""
        k = 0
        For i = Len(intreg) To 1 Step -1
            s = Mid$(intreg, i, 1) & s
            k = k + 1
            If k Mod 3 = 0 And i > 1 Then s = sepMii & s
        Next i
        intreg = s
    End If
    s = semn & intreg
    If zecimale > 0 Then
        parteZec = Right$(String$(zecimale, "0") & Format$(frN, "0"), zecimale)
        If natural Then
            Do While Len(parteZec) > 0 And Right$(parteZec, 1) = "0"
                parteZec = Left$(parteZec, Len(parteZec) - 1)
            Loop
        End If
        If Len(parteZec) > 0 Then s = s & sepZec & parteZec
    End If
    NumarFormat = s
End Function

' "dd.mm.yyyy", "dd.mm.yy", "ddmmyyyy", "yyyymmdd", "dd/mm/yyyy", "mm/dd/yyyy", "yyyy-mm-dd", "d.m.yyyy"
Public Function DataFormat(ByVal d As Date, ByVal forma As String) As String
    Dim s As String

    s = forma
    s = Replace(s, "yyyy", CStr(Year(d)))
    s = Replace(s, "yy", Right$(CStr(Year(d)), 2))
    s = Replace(s, "dd", Right$("0" & Day(d), 2))
    s = Replace(s, "mm", Right$("0" & Month(d), 2))
    If InStr(s, "d") > 0 Then s = Replace(s, "d", CStr(Day(d)))
    If InStr(s, "m") > 0 Then s = Replace(s, "m", CStr(Month(d)))
    DataFormat = s
End Function

' "Demo Corp AG (903012)" -> "903012"
Public Function DinParanteze(ByVal s As String) As String
    Dim p As Long, q As Long

    p = InStrRev(s, "(")
    If p = 0 Then Exit Function
    q = InStr(p, s, ")")
    If q = 0 Then q = Len(s) + 1
    DinParanteze = Trim$(Mid$(s, p + 1, q - p - 1))
End Function

' "Demo Corp AG (903012)" -> "Demo Corp AG"
Public Function FaraParanteze(ByVal s As String) As String
    Dim p As Long

    p = InStr(s, "(")
    If p > 1 Then FaraParanteze = Trim$(Left$(s, p - 1)) Else FaraParanteze = ""
End Function

' COD:n - primul cuvant, doar daca are exact n cifre (de ex. SCB Ind. "555 - Engineering services" -> 555;
' "Empty" sau alt text -> ""). FARA_COD:n = "DA" cand nu e un astfel de cod (pentru un pas DACA).
Public Function CodCifre(ByVal s As String, ByVal n As Long) As String
    Dim i As Long

    s = PrimulCuvant(s)
    If n <= 0 Or Len(s) <> n Then Exit Function
    For i = 1 To n
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    CodCifre = s
End Function

Public Function PrimulCuvant(ByVal s As String) As String
    Dim p As Long

    s = Trim$(s)
    p = InStr(s, " ")
    If p > 0 Then PrimulCuvant = Left$(s, p - 1) Else PrimulCuvant = s
End Function

' "PO 12345678" -> "12345678" (si "PO: 123", "PO-123", "PO123"). Alt text ramane la fel
' ("POLAND" nu e un PO). Doar "PO" -> "".
Public Function FaraPrefixPO(ByVal s As String) As String
    Dim t As String, urm As String

    t = Trim$(s)
    If UCase$(Left$(t, 2)) = "PO" Then
        urm = Mid$(t, 3, 1)
        If Not EsteLitera(urm) Then
            t = Mid$(t, 3)
            Do While Len(t) > 0
                If InStr(" .:-#/", Left$(t, 1)) = 0 Then Exit Do
                t = Mid$(t, 2)
            Loop
        End If
    End If
    FaraPrefixPO = Trim$(t)
End Function

' DOAR_PO: numarul unui PO scris cu "PO" in fata ("PO8700000001", "PO 87000002", "PO-Nr. 4711234",
' "E-Mail 17.11.2026, PO 7700012345") -> cel mai lung numar de dupa "PO" (cel putin 5 cifre).
' Alt text ("POLAND", "REPORT 123456", "Verrechnungsmodel PT-DC", un numar fara "PO") -> "".
Public Function NumarPO(ByVal s As String) As String
    Dim t As String, u As String, nr As String
    Dim inainte As String, dupa As String
    Dim p As Long

    t = Trim$(s)
    u = UCase$(t)
    p = InStr(1, u, "PO", vbBinaryCompare)
    Do While p > 0
        If p > 1 Then inainte = Mid$(t, p - 1, 1) Else inainte = ""
        If p + 2 <= Len(t) Then dupa = Mid$(t, p + 2, 1) Else dupa = ""
        If Not EsteLitera(inainte) And Not EsteLitera(dupa) Then
            nr = CelMaiLungNumar(Mid$(t, p + 2))
            If Len(nr) >= 5 Then
                NumarPO = nr
                Exit Function
            End If
        End If
        If p + 2 > Len(u) Then Exit Do
        p = InStr(p + 2, u, "PO", vbBinaryCompare)
    Loop
End Function

' INLOCUIESTE:ZLAW=ZLA3;S30=SGK - valoarea egala (fara majuscule si spatii la capete) cu una din
' stanga devine cea din dreapta; alta valoare ramane la fel. "*" in stanga = orice alta valoare
' (de ex. INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03); regulile exacte au intaietate, oriunde ar fi "*".
Public Function InlocuiesteValoare(ByVal s As String, ByVal reguli As String) As String
    Dim parti() As String
    Dim k As Long, p As Long
    Dim implicit As String, areImplicit As Boolean

    InlocuiesteValoare = s
    parti = Split(reguli, ";")
    For k = LBound(parti) To UBound(parti)
        p = InStr(parti(k), "=")
        If p > 1 Then
            If Trim$(Left$(parti(k), p - 1)) = "*" Then
                implicit = Trim$(Mid$(parti(k), p + 1))
                areImplicit = True
            ElseIf StrComp(Trim$(s), Trim$(Left$(parti(k), p - 1)), vbTextCompare) = 0 Then
                InlocuiesteValoare = Trim$(Mid$(parti(k), p + 1))
                Exit Function
            End If
        End If
    Next k
    If areImplicit Then InlocuiesteValoare = implicit
End Function

Private Function AreCifra(ByVal s As String) As Boolean
    Dim i As Long

    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "0" And Mid$(s, i, 1) <= "9" Then
            AreCifra = True
            Exit Function
        End If
    Next i
End Function

' Valoarea pe un rand nou (vbCrLf in fata), doar daca nu apare deja in textAnterior:
' de ex. K35 sub descriere, cand descrierea nu il contine. Compara fara majuscule si
' spatii duble, ca "cuvant" intreg (123 nu e gasit in 41234); "PO 123" e gasit si ca "123".
' Fara text inainte: doar valoarea. Valoare goala: "".
Public Function RandNouDacaLipseste(ByVal textAnterior As String, ByVal valoare As Variant, ByVal text As String) As String
    Dim s As String, t As String, fara As String

    s = TextSimplu(valoare, text)
    If Len(s) = 0 Then Exit Function
    t = NormalizeazaText(textAnterior)
    If Len(t) = 0 Then
        RandNouDacaLipseste = s
        Exit Function
    End If
    If ContineCuvant(t, NormalizeazaText(s)) Then Exit Function
    fara = NormalizeazaText(FaraPrefixPO(s))
    If Len(fara) > 0 Then
        If ContineCuvant(t, fara) Then Exit Function
    End If
    RandNouDacaLipseste = vbCrLf & s
End Function

' PO-ul (de ex. din Vertragsnummer, la W04) si in textul facturii: "PO <numar>" pe un rand nou,
' doar daca valoarea e un PO (ca DOAR_PO: "PO8700000001" -> 8700000001) si numarul nu e deja
' in textul de dinainte, scris din alt camp: "PO 8700000001", "PO8700000001", "PO-Nr. 8700000001"
' sau doar numarul. Alt text (de ex. "Verrechnungsmodel PT-DC") sau gol: "" (nu e o problema).
Public Function RandNouPO(ByVal textAnterior As String, ByVal valoare As Variant, ByVal text As String) As String
    Dim nr As String

    nr = NumarPO(TextAfisat(valoare, text))
    If Len(nr) = 0 Then Exit Function
    If ContineCuvant(NormalizeazaText(textAnterior), "po" & nr) Then Exit Function
    RandNouPO = RandNouDacaLipseste(textAnterior, "PO " & nr, "PO " & nr)
End Function

' Textul valorii pentru un rand de text: numerele fara separatori de mii si fara exponent
' (4500000001, nu 4,50E+09 cum o poate afisa o coloana ingusta), datele dd.mm.yyyy.
' Il folosesc si campurile legate cu + (Sabloane: "Kostenstelle [1]+L35").
Public Function TextSimplu(ByVal valoare As Variant, ByVal text As String) As String
    Dim x As Double

    If EsteDataValoare(valoare) Then
        TextSimplu = DataFormat(CDate(valoare), "dd.mm.yyyy")
    ElseIf EsteNumar(valoare, x) Then
        TextSimplu = NumarFormat(x, "0,##")
    Else
        TextSimplu = TextAfisat(valoare, text)
    End If
End Function

' cautat apare in text ca bucata intreaga (fara litera sau cifra lipita inainte sau dupa)?
Private Function ContineCuvant(ByVal text As String, ByVal cautat As String) As Boolean
    Dim p As Long
    Dim inainte As String, dupa As String

    If Len(cautat) = 0 Then Exit Function
    p = InStr(1, text, cautat, vbBinaryCompare)
    Do While p > 0
        If p > 1 Then inainte = Mid$(text, p - 1, 1) Else inainte = ""
        dupa = Mid$(text, p + Len(cautat), 1)
        If Not EsteLiteraSauCifra(inainte) And Not EsteLiteraSauCifra(dupa) Then
            ContineCuvant = True
            Exit Function
        End If
        p = InStr(p + 1, text, cautat, vbBinaryCompare)
    Loop
End Function

Private Function EsteLitera(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    EsteLitera = (UCase$(ch) <> LCase$(ch))
End Function

Private Function EsteLiteraSauCifra(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    EsteLiteraSauCifra = EsteLitera(ch) Or (ch >= "0" And ch <= "9")
End Function

' Cel mai lung sir de cifre (cel putin 3): "for PO 4500000001" -> "4500000001"
Public Function CelMaiLungNumar(ByVal s As String) As String
    Dim i As Long, ch As String, cur As String, best As String

    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = ""
        If ch >= "0" And ch <= "9" And Len(ch) = 1 Then
            cur = cur & ch
        Else
            If Len(cur) > Len(best) Then best = cur
            cur = ""
        End If
    Next i
    If Len(best) >= 3 Then CelMaiLungNumar = best
End Function

' =====================================================================
'  4. Pasii: {F:camp} sau {F:camp|forma}
' =====================================================================
Public Function Substituent(ByVal camp As String, ByVal forma As String) As String
    Substituent = "{F:" & camp & IIf(Len(forma) > 0, "|" & forma, "") & "}"
End Function

' Campurile folosite intr-un text, despartite prin vbLf (fara forma).
Public Function CampuriDinText(ByVal s As String) As String
    Dim p As Long, q As Long, interior As String, camp As String, forma As String
    Dim lista As String

    p = InStr(s, "{F:")
    Do While p > 0
        q = InStr(p, s, "}")
        If q = 0 Then Exit Do
        interior = Mid$(s, p + 3, q - p - 3)
        DesparteSubstituent interior, camp, forma
        If Len(camp) > 0 Then
            If InStr(1, vbLf & lista & vbLf, vbLf & camp & vbLf, vbTextCompare) = 0 Then
                If Len(lista) > 0 Then lista = lista & vbLf
                lista = lista & camp
            End If
        End If
        p = InStr(q, s, "{F:")
    Loop
    CampuriDinText = lista
End Function

' "Menge [1]|0,00" -> camp "Menge [1]", forma "0,00"
Public Sub DesparteSubstituent(ByVal interior As String, ByRef camp As String, ByRef forma As String)
    Dim p As Long

    p = InStrRev(interior, "|")
    If p > 0 Then
        camp = Trim$(Left$(interior, p - 1))
        forma = Trim$(Mid$(interior, p + 1))
    Else
        camp = Trim$(interior)
        forma = ""
    End If
End Sub

' "Menge [1]" -> baza "Menge", index 1 (0 daca nu e camp de tabel)
Public Function IndexTabel(ByVal camp As String, ByRef baza As String) As Long
    Dim p As Long, q As Long, s As String

    baza = camp
    p = InStrRev(camp, " [")
    If p = 0 Then Exit Function
    q = InStr(p, camp, "]")
    If q = 0 Then Exit Function
    s = Mid$(camp, p + 2, q - p - 2)
    If Len(s) = 0 Or Len(s) > 2 Then Exit Function
    If Not (Left$(s, 1) >= "0" And Left$(s, 1) <= "9" And Right$(s, 1) >= "0" And Right$(s, 1) <= "9") Then Exit Function
    baza = Left$(camp, p - 1)
    IndexTabel = CLng(s)
End Function

' =====================================================================
'  Interne
' =====================================================================
Private Function EsteAncora(ByRef AR As Variant, ByRef AC As Variant, ByVal r As Long, ByVal c As Long) As Boolean
    EsteAncora = (CLng(AR(r, c)) = r And CLng(AC(r, c)) = c)
End Function

Private Function EsteGol(ByVal v As Variant) As Boolean
    If IsEmpty(v) Or IsNull(v) Then
        EsteGol = True
    ElseIf VarType(v) = vbString Then
        EsteGol = (Len(Trim$(Replace(CStr(v), ChrW$(160), " "))) = 0)
    End If
End Function

Private Function NumarLitere(ByVal s As String) As Long
    Dim i As Long, ch As String, n As Long

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            n = n + 1
        ElseIf AscW(ch) >= 192 And AscW(ch) <= 591 Then
            n = n + 1                           ' litere cu diacritice (Latin-1, Latin Extended)
        End If
    Next i
    NumarLitere = n
End Function

Private Function StrangeSpatii(ByVal s As String) As String
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    StrangeSpatii = s
End Function

Private Function NumeFolosit(ByRef C1() As Variant, ByVal n As Long, ByVal nume As String) As Boolean
    Dim i As Long

    For i = 1 To n
        If StrComp(CStr(C1(CA_NUME, i)), nume, vbTextCompare) = 0 Then
            NumeFolosit = True
            Exit Function
        End If
    Next i
End Function

' (coloana, rand) -> (rand, coloana), doar primele n
Private Function Transpune(ByRef T() As Variant, ByVal n As Long, ByVal nCol As Long) As Variant
    Dim rez() As Variant
    Dim i As Long, c As Long

    ReDim rez(1 To IIf(n > 0, n, 1), 1 To nCol)
    For i = 1 To n
        For c = 1 To nCol
            rez(i, c) = T(c, i)
        Next c
    Next i
    Transpune = rez
End Function

' =====================================================================
'  Coloana unui export (pas EXPORT: nume;coloana;COMENZI|FACTURI):
'  litera coloanei (B, AA) sau numele din capul de tabel (de ex. "SD Doc."; variante cu |:
'  in exporturi coloana poate fi alta, dupa ce coloane are lista).
'   antete = capul de tabel (rand 1), orice margini; 0 = nu l-am gasit
' =====================================================================
Public Function ColoanaExport(ByVal col As String, ByRef antete As Variant) As Long
    Dim i As Long, n As Long, k As Long
    Dim c As String, cauta As String
    Dim variante() As String

    ' mai multe nume posibile, despartite prin | (de ex. Sold-To Party|Sold-To Pt|Customer): prima gasita
    If InStr(col, "|") > 0 Then
        variante = Split(col, "|")
        For i = LBound(variante) To UBound(variante)
            n = ColoanaExport(variante(i), antete)
            If n > 0 Then
                ColoanaExport = n
                Exit Function
            End If
        Next i
        Exit Function
    End If
    col = Trim$(col)
    If Len(col) >= 1 And Len(col) <= 3 Then
        For i = 1 To Len(col)
            c = UCase$(Mid$(col, i, 1))
            If c < "A" Or c > "Z" Then Exit For
            n = n * 26 + Asc(c) - 64
        Next i
        If i > Len(col) Then
            ColoanaExport = n
            Exit Function
        End If
    End If
    cauta = NormalizeazaText(col)
    For k = LBound(antete) To UBound(antete)
        If NormalizeazaText(CStr(antete(k))) = cauta Then
            ColoanaExport = k - LBound(antete) + 1
            Exit Function
        End If
    Next k
End Function

' Pasul foloseste formularul recunoscut: scrie valori din el ({F:...}) sau il incarca intreg in SAP
' ({CALE_FISIER}, de ex. POE: tot template-ul intra in tranzactia de upload).
Public Function PasFolosesteFormular(ByVal valoare As String) As Boolean
    PasFolosesteFormular = (InStr(valoare, "{F:") > 0 Or InStr(1, valoare, "{CALE_FISIER}", vbTextCompare) > 0)
End Function

' =====================================================================
'  Facturile in ordinea comenzilor (liste cu vbCrLf intre elemente).
'  VF04 factureaza lista in ordinea client (Sold-to), apoi comanda, iar
'  numerele de factura cresc in aceasta ordine (verificat pe S4, 18.11.2026:
'  25 de comenzi, 6 clienti). Deci: comenzile sortate (client, comanda)
'  primesc pe rand facturile sortate crescator; rezultatul e in ordinea
'  comenzilor. "" = nu se poate (alt numar de facturi decat de comenzi,
'  de ex. mai multe comenzi pe o factura): facturile raman cum le da SAP.
' =====================================================================
Public Function FacturiInOrdineaComenzilor(ByVal comenzi As String, ByVal clienti As String, ByVal facturi As String) As String
    Dim c() As String, k() As String, f() As String
    Dim idx() As Long, rez() As String
    Dim n As Long, i As Long, j As Long, t As Long
    Dim ts As String

    c = Split(comenzi, vbCrLf)
    k = Split(clienti, vbCrLf)
    f = Split(facturi, vbCrLf)
    n = UBound(c) + 1
    If n < 1 Or UBound(k) + 1 <> n Or UBound(f) + 1 <> n Then Exit Function

    ' facturile crescator
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If CheieSortare(f(j - 1)) <= CheieSortare(f(j)) Then Exit For
            ts = f(j - 1): f(j - 1) = f(j): f(j) = ts
        Next j
    Next i
    ' comenzile in ordinea VF04: client, apoi comanda
    ReDim idx(0 To n - 1)
    For i = 0 To n - 1
        idx(i) = i
    Next i
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If CheieSortare(k(idx(j - 1))) & "|" & CheieSortare(c(idx(j - 1))) <= _
               CheieSortare(k(idx(j))) & "|" & CheieSortare(c(idx(j))) Then Exit For
            t = idx(j - 1): idx(j - 1) = idx(j): idx(j) = t
        Next j
    Next i
    ReDim rez(0 To n - 1)
    For i = 0 To n - 1
        rez(idx(i)) = f(i)
    Next i
    FacturiInOrdineaComenzilor = Join(rez, vbCrLf)
End Function

' Cheie de sortare: numerele aliniate la dreapta (11 < 100), textele la fel, fara spatii la capete.
Private Function CheieSortare(ByVal s As String) As String
    s = Trim$(s)
    CheieSortare = Right$(String$(20, "0") & s, 20)
End Function

' ---------------------------------------------------------------------
'  Tichete (v3.70): un fisier din tichet care nu e formular invatat nu
'  merge la sistemul fara formular (S4, mass upload). AFC0004896, un
'  tichet PPD, a fost incarcat asa in PHL si inchis cu facturile altei
'  rulari. Template-urile S4 / POE sunt recunoscute (REC_VARIANTA).
' ---------------------------------------------------------------------
Public Function TichetFaraFormular(ByVal stare As String, ByVal tichetSysId As String) As Boolean
    If Len(Trim$(tichetSysId)) = 0 Then Exit Function
    TichetFaraFormular = (stare <> REC_DA And stare <> REC_VARIANTA)
End Function

' Pe un singur paragraf: in lista de tichete motivul scurt se taie la primul rand gol.
Public Function MesajTichetFaraFormular(ByVal tichet As String, ByVal cale As String, ByVal motiv As String) As String
    Dim nume As String
    Dim p As Long

    nume = cale
    p = InStrRev(nume, "\")
    If p > 0 Then nume = Mid$(nume, p + 1)
    MesajTichetFaraFormular = "Tichetul " & tichet & ": fisierul '" & nume & "' nu e un formular invatat" & _
                              IIf(Len(Trim$(motiv)) > 0, " (" & Trim$(motiv) & ")", "") & _
                              ". Nu il incarc in SAP: fa tichetul de mana sau invata formularul (Panou > Sablon fisier)."
End Function
