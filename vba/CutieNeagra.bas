Attribute VB_Name = "CutieNeagra"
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
'  CutieNeagra (v4.02, doar Windows) - dupa fiecare pas, robotul copiaza
'  in memorie ecranul din fata (SAP, cu popup-ul lui; nu Excel). Raman
'  ultimele Config CutieNeagra (10) copii ale tichetului curent, 16 biti
'  pe pixel, cel mult ~96 MB, fara nimic scris pe disc. La o oprire (si la
'  un tichet cu problema intr-o lista) le scrie ca JPEG, cu Log-ul
'  tichetului, pasii si cutie.txt, intr-un zip in
'  <Downloads>\Robot SAP cutie neagra, gata de trimis in conversatie.
'  Raman ultimele 30 de cutii. Doar citeste ecranul (o copie dureaza cativa
'  ms); o problema de aici ajunge doar in Log. 0 = oprita.
' =====================================================================

Private Const DOSAR_CUTIE As String = "Robot SAP cutie neagra"
Private Const PAS_JURNAL As String = "Cutie neagra"
Private Const MAX_ETICHETA As Long = 200

Private mActiva As Boolean           ' Start a pornit-o pentru tichetul curent
Private mCapacitate As Long          ' locuri in inel (0 = nimic alocat)
Private mNrFacute As Long            ' copii de la Start
Private mBmp() As LongPtr            ' bitmap-urile (16 biti), refolosite de la un tichet la altul
Private mLat() As Long
Private mInalt() As Long
Private mEticheta() As String        ' pasul si rezultatul
Private mFereastra() As String       ' fereastra din fata
Private mOra() As String
Private mRandLog As Long             ' primul rand din Log al tichetului
Private mSalvata As String           ' cutia tichetului curent, deja salvata
Private mUltima As String

' La inceputul fiecarui tichet (si al unei rulari fara tichet): inelul se goleste, bitmap-urile raman.
Public Sub Start()
    Dim cerut As Long, n As Long, lat As Long, inalt As Long
    Dim ws As Worksheet

    On Error GoTo Gata
    mActiva = False
    mNrFacute = 0
    mSalvata = ""
    cerut = CutieLogica.NrCapturiCutie(Setari.CfgOptional("CutieNeagra", CStr(CutieLogica.CUTIE_IMPLICIT)))
    If cerut <= 0 Then
        Elibereaza
        Exit Sub
    End If
    Capturi.MarimeEcran lat, inalt
    n = CutieLogica.CapacitateCutie(cerut, lat, inalt)
    If n <> mCapacitate Then
        Elibereaza
        ReDim mBmp(0 To n - 1)
        ReDim mLat(0 To n - 1)
        ReDim mInalt(0 To n - 1)
        ReDim mEticheta(0 To n - 1)
        ReDim mFereastra(0 To n - 1)
        ReDim mOra(0 To n - 1)
        mCapacitate = n
    End If
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
    mRandLog = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    mActiva = True
Gata:
End Sub

' Dupa un pas (sau la oprire): copia ecranului din fata, in memorie. Excel in fata = nimic.
Public Sub Captura(ByVal eticheta As String)
    Dim h As LongPtr
    Dim x0 As Long, y0 As Long, x1 As Long, y1 As Long
    Dim loc As Long

    If Not mActiva Or mCapacitate <= 0 Then Exit Sub
    On Error GoTo Gata
    h = GetForegroundWindow()
    If h = 0 Then Exit Sub
    If ClasaFereastra(h) = "XLMAIN" Then Exit Sub
    If Not Capturi.ZonaFereastra(h, x0, y0, x1, y1) Then Exit Sub
    loc = mNrFacute Mod mCapacitate
    If Capturi.CopiazaZona(x0, y0, x1 - x0, y1 - y0, mBmp(loc), mLat(loc), mInalt(loc)) Then
        mEticheta(loc) = Left$(eticheta, MAX_ETICHETA)
        mFereastra(loc) = Left$(DescrieFereastra(h), MAX_ETICHETA)
        mOra(loc) = Format$(Now, "hh:nn:ss")
        mNrFacute = mNrFacute + 1
    End If
Gata:
End Sub

' La oprire: copiile ca JPEG + Log-ul tichetului + pasii, intr-un zip. Intoarce calea ("" = cutia e oprita sau
' nu a mers; motivul e in Log). A doua oara la acelasi tichet: aceeasi cale, fara alt zip.
Public Function Salveaza(ByVal motiv As String, ByVal tichet As String, ByVal foaiePasi As String) As String
    Dim baza As String, dosar As String, numeJpg As String, text As String, zip As String, problema As String
    Dim n As Long, i As Long, loc As Long, scrise As Long

    If Not mActiva Then Exit Function
    If Len(mSalvata) > 0 Then
        Salveaza = mSalvata
        Exit Function
    End If
    On Error GoTo Esec
    Application.StatusBar = "Robot SAP: fac cutia neagra (ultimele ecrane si Log-ul)..."
    baza = Fisier.DosarDownloads() & "\" & DOSAR_CUTIE
    dosar = baza & "\" & Format$(Now, "yyyy-mm-dd_hhnnss") & _
            IIf(Len(tichet) > 0, "_" & Left$(CutieLogica.FaraInterzise(tichet), 40), "")
    Capturi.AsiguraDosar dosar
    n = CutieLogica.CapturiPastrate(mNrFacute, mCapacitate)
    text = "Robot SAP - cutia neagra" & vbCrLf & _
           "Motiv: " & UnRand(motiv) & vbCrLf & _
           IIf(Len(tichet) > 0, "Tichet: " & tichet & vbCrLf, "") & _
           "Salvata: " & Format$(Now, "dd.mm.yyyy hh:nn:ss") & vbCrLf & _
           "Ultimele " & n & " ecrane (din " & mNrFacute & " ale tichetului), de la cel mai vechi; dupa fiecare pas:" & vbCrLf & vbCrLf & _
           "Nr" & vbTab & "Ora" & vbTab & "Pas" & vbTab & "Fereastra din fata" & vbTab & "Fisier" & vbCrLf
    For i = 0 To n - 1
        loc = CutieLogica.SlotCutie(mNrFacute, mCapacitate, i)
        numeJpg = CutieLogica.NumeCapturaCutie(i + 1, mEticheta(loc)) & ".jpg"
        If Capturi.SalveazaBitmapJpeg(mBmp(loc), dosar & "\" & numeJpg) Then
            scrise = scrise + 1
        Else
            numeJpg = "(nu am putut-o salva)"
        End If
        text = text & (i + 1) & vbTab & mOra(loc) & vbTab & UnRand(mEticheta(loc)) & vbTab & UnRand(mFereastra(loc)) & _
               vbTab & numeJpg & vbCrLf
    Next i
    Capturi.ScrieText dosar & "\cutie.txt", text
    Capturi.ExportaFoaieDeLa Foi.FOAIE_LOG, dosar & "\log.txt", Foi.RAND_CAP_LOG, mRandLog
    If Len(foaiePasi) > 0 Then Capturi.ExportaFoaieDeLa foaiePasi, dosar & "\pasi.txt", 0, 1
    zip = Capturi.Arhiveaza(dosar, False)
    If Len(zip) = 0 Then zip = dosar
    Application.StatusBar = False
    mSalvata = zip
    mUltima = zip
    Jurnal.Scrie PAS_JURNAL, "ultimele " & scrise & " ecrane si Log-ul tichetului, de trimis in conversatie: " & zip
    StergeVechi baza
    Salveaza = zip
    Exit Function
Esec:
    problema = Err.Description                  ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Application.StatusBar = False
    Jurnal.Scrie PAS_JURNAL, "nu am putut face cutia neagra (" & problema & ")"
End Function

' Sfarsitul rularii: memoria inapoi la Windows.
Public Sub Elibereaza()
    Dim i As Long

    On Error Resume Next
    For i = 0 To mCapacitate - 1
        If mBmp(i) <> 0 Then DeleteObject mBmp(i)
    Next i
    Erase mBmp
    Erase mLat
    Erase mInalt
    Erase mEticheta
    Erase mFereastra
    Erase mOra
    mCapacitate = 0
    mNrFacute = 0
    mActiva = False
    On Error GoTo 0
End Sub

' Ultima cutie (zip sau dosar): din sesiunea asta, altfel cea mai noua din Downloads. "" = niciuna.
Public Function Ultima() As String
    Dim baza As String, f As String, cea As String

    On Error GoTo Gata
    If Len(mUltima) > 0 Then
        If Len(Dir(mUltima, vbDirectory)) > 0 Then
            Ultima = mUltima
            Exit Function
        End If
    End If
    baza = Fisier.DosarDownloads() & "\" & DOSAR_CUTIE
    f = Dir(baza & "\*.zip")
    Do While Len(f) > 0
        If StrComp(f, cea, vbBinaryCompare) > 0 Then cea = f
        f = Dir()
    Loop
    If Len(cea) > 0 Then Ultima = baza & "\" & cea
Gata:
End Function

' Meniul Unelte: Explorer cu ultima cutie selectata, ca s-o tragi in conversatie.
Public Sub ArataUltima()
    Dim cale As String

    cale = Ultima()
    If Len(cale) = 0 Then
        MsgBox "Nu am inca nicio cutie neagra. Robotul o face singur la o oprire, in Downloads\" & DOSAR_CUTIE & ".", _
               vbInformation, "Robot SAP"
        Exit Sub
    End If
    Capturi.ArataInExplorer cale
End Sub

' Raman doar ultimele CutieLogica.CUTII_PASTRATE cutii (zip si dosar).
Private Sub StergeVechi(ByVal baza As String)
    Dim f As String, nume As String, deSters As String, cale As String
    Dim parti() As String
    Dim i As Long

    On Error Resume Next
    f = Dir(baza & "\*", vbDirectory)
    Do While Len(f) > 0
        If f <> "." And f <> ".." Then
            If LCase$(Right$(f, 4)) = ".zip" Then
                nume = nume & Left$(f, Len(f) - 4) & vbLf
            ElseIf (GetAttr(baza & "\" & f) And vbDirectory) = vbDirectory Then
                nume = nume & f & vbLf
            End If
        End If
        f = Dir()
    Loop
    deSters = CutieLogica.CutiiDeSters(nume, CutieLogica.CUTII_PASTRATE)
    If Len(deSters) = 0 Then Exit Sub
    parti = Split(deSters, vbLf)
    For i = 0 To UBound(parti)
        cale = baza & "\" & parti(i)
        If Len(Dir(cale & ".zip")) > 0 Then Kill cale & ".zip"
        If Len(Dir(cale, vbDirectory)) > 0 Then
            Kill cale & "\*.*"
            RmDir cale
        End If
    Next i
    On Error GoTo 0
End Sub

Private Function UnRand(ByVal s As String) As String
    UnRand = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
End Function
