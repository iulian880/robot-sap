Attribute VB_Name = "CutieLogica"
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
'  CutieLogica (v4.02) - regulile pure ale cutiei negre (CutieNeagra):
'  cate capturi, unde sta fiecare in inel, numele fisierelor si ce cutii
'  vechi se sterg. Fara Excel si fara Windows (testat in LibreOffice).
' =====================================================================

Public Const CUTIE_IMPLICIT As Long = 10            ' capturi tinute in memorie (Config CutieNeagra)
Public Const CUTII_PASTRATE As Long = 30            ' cutii (zip + dosar) pastrate in Downloads
Private Const CUTIE_MAX As Long = 30
Private Const MEMORIE_CUTIE As Double = 100663296   ' 96 MB, cel mult, pentru toate capturile din memorie
Private Const OCTETI_PIXEL As Long = 2              ' 16 biti pe pixel
Private Const MAX_NUME As Long = 60
Private Const INTERZISE As String = "\/:*?""<>|"

' Config CutieNeagra: cate capturi tine robotul (0 = oprita, cel mult 30). Gol sau text = CUTIE_IMPLICIT.
Public Function NrCapturiCutie(ByVal text As String) As Long
    Dim t As String
    Dim n As Double

    t = Trim$(text)
    If Len(t) = 0 Or Not IsNumeric(t) Then
        NrCapturiCutie = CUTIE_IMPLICIT
        Exit Function
    End If
    n = Val(Replace(t, ",", "."))
    If n < 0 Then n = 0
    If n > CUTIE_MAX Then n = CUTIE_MAX
    NrCapturiCutie = CLng(Int(n))
End Function

' Cate capturi incap in MEMORIE_CUTIE (cel mult cerut, cel putin 1), daca fiecare ar fi cat tot ecranul
' (latime x inaltime, 16 biti pe pixel, randurile aliniate la 4 octeti). Ecran necunoscut = cerut.
Public Function CapacitateCutie(ByVal cerut As Long, ByVal latime As Long, ByVal inaltime As Long) As Long
    Dim octeti As Double, n As Double

    If cerut <= 0 Then Exit Function
    If latime <= 0 Or inaltime <= 0 Then
        CapacitateCutie = cerut
        Exit Function
    End If
    octeti = CDbl(((CDbl(latime) * OCTETI_PIXEL + 3) \ 4) * 4) * inaltime
    n = Int(MEMORIE_CUTIE / octeti)
    If n < 1 Then n = 1
    If n > cerut Then n = cerut
    CapacitateCutie = CLng(n)
End Function

' Cate capturi sunt in inel dupa nrFacute capturi.
Public Function CapturiPastrate(ByVal nrFacute As Long, ByVal capacitate As Long) As Long
    If nrFacute <= 0 Or capacitate <= 0 Then Exit Function
    If nrFacute < capacitate Then
        CapturiPastrate = nrFacute
    Else
        CapturiPastrate = capacitate
    End If
End Function

' Locul din inel al capturii a i-a pastrate (0 = cea mai veche), dupa nrFacute capturi.
' Captura j (de la 0) sta in locul j Mod capacitate.
Public Function SlotCutie(ByVal nrFacute As Long, ByVal capacitate As Long, ByVal i As Long) As Long
    If capacitate <= 0 Then Exit Function
    If nrFacute > capacitate Then
        SlotCutie = (nrFacute + i) Mod capacitate
    Else
        SlotCutie = i Mod capacitate
    End If
End Function

' Numele fisierului unei capturi, fara extensie: 01_pas16_TASTE_ok.
Public Function NumeCapturaCutie(ByVal ordine As Long, ByVal eticheta As String) As String
    Dim e As String

    e = Left$(FaraInterzise(eticheta), MAX_NUME)
    Do While Right$(e, 1) = "_" And Len(e) > 0
        e = Left$(e, Len(e) - 1)
    Loop
    NumeCapturaCutie = Format$(ordine, "00") & IIf(Len(e) > 0, "_" & e, "")
End Function

' Textul fara caracterele interzise in numele de fisier, fara spatii si fara caractere de control (cu _).
Public Function FaraInterzise(ByVal s As String) As String
    Dim i As Long
    Dim ch As String, rez As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(INTERZISE, ch) > 0 Or AscW(ch) < 33 Then ch = "_"
        If Not (ch = "_" And Right$(rez, 1) = "_") Then rez = rez & ch
    Next i
    FaraInterzise = rez
End Function

' Cutiile de sters (cele mai vechi), ca sa raman cu cel mult pastrate. nume: numele cutiilor (dosare si zip-uri,
' fara .zip), despartite prin vbLf, in orice ordine si cu dubluri; incep cu data (aaaa-ll-zz_hhmmss).
' Intoarce numele de sters, despartite prin vbLf ("" = nimic).
Public Function CutiiDeSters(ByVal nume As String, ByVal pastrate As Long) As String
    Dim parti() As String, lista() As String
    Dim i As Long, j As Long, n As Long
    Dim t As String, rez As String
    Dim dublura As Boolean

    If Len(nume) = 0 Then Exit Function
    If pastrate < 0 Then pastrate = 0
    parti = Split(nume, vbLf)
    ReDim lista(0 To UBound(parti))
    n = 0
    For i = 0 To UBound(parti)
        t = Trim$(Replace(parti(i), vbCr, ""))
        If Len(t) > 0 Then
            dublura = False
            For j = 0 To n - 1
                If StrComp(lista(j), t, vbTextCompare) = 0 Then dublura = True
            Next j
            If Not dublura Then
                ' insertie in ordine crescatoare
                j = n - 1
                Do While j >= 0
                    If StrComp(lista(j), t, vbBinaryCompare) <= 0 Then Exit Do
                    lista(j + 1) = lista(j)
                    j = j - 1
                Loop
                lista(j + 1) = t
                n = n + 1
            End If
        End If
    Next i
    For i = 0 To n - pastrate - 1
        rez = rez & IIf(Len(rez) > 0, vbLf, "") & lista(i)
    Next i
    CutiiDeSters = rez
End Function
