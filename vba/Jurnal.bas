Attribute VB_Name = "Jurnal"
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
'  Jurnal - scrie fiecare pas in foaia "Log" (capul pe randul 6):
'  Ora | Sistem | Clasa | Titlu | Pas | Taste | Mesaj
'  Clasa si Titlu sunt ale ferestrei din prim-plan in acel moment.
'  Randul se scrie dintr-o singura atribuire (un tablou).
'
'  NotaLenta / PreiaLente: orice operatie care tine Excel ocupat (fara
'  sa se poata redesena) peste un prag se noteaza aici, iar Flux scrie
'  dupa pas un rand "LENT: ..." in Log. Asa se vede pe date reale ce
'  anume face Excel sa para "Not responding".
' =====================================================================

Private mLente As String
' v3.79 (N4): peste LOG_MAX_RANDURI randuri, cele mai vechi merg intr-un .txt (Downloads\Robot SAP Log arhiva); raman ultimele
Private Const LOG_MAX_RANDURI As Long = 20000
Private Const LOG_RAMAN As Long = 5000
Private mFisierText As String        ' v3.93: copia text a Log-ului de azi (Downloads\Robot SAP Log arhiva\Log_zilnic_<zi>.txt)

' v3.79 (N4): Log-ul nu mai creste fara limita (registrul se salva tot mai greu). La pornirea unei rulari, daca are
' peste LOG_MAX_RANDURI randuri, cele mai vechi se scriu intr-un fisier text (cu tab-uri, ca foaia) si se sterg din
' foaie; raman ultimele LOG_RAMAN. Randurile se sterg doar daca fisierul s-a scris. Nu ridica niciodata erori.
Public Sub ArhiveazaDacaMare()
    Dim ws As Worksheet
    Dim v As Variant, linii() As String, cel() As String
    Dim prim As Long, ultim As Long, pana As Long, r As Long, c As Long
    Dim dosar As String, cale As String

    On Error GoTo Gata
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
    prim = Foi.RAND_CAP_LOG + 1
    ultim = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If ultim - Foi.RAND_CAP_LOG <= LOG_MAX_RANDURI Then Exit Sub
    pana = ultim - LOG_RAMAN
    v = ws.Range(ws.Cells(prim, 1), ws.Cells(pana, Foi.L_NR_COL)).Value
    ReDim linii(0 To pana - prim + 1)
    ReDim cel(1 To Foi.L_NR_COL)
    For c = 1 To Foi.L_NR_COL
        cel(c) = Replace(CStr(ws.Cells(Foi.RAND_CAP_LOG, c).Value), vbTab, " ")
    Next c
    linii(0) = Join(cel, vbTab)
    For r = 1 To UBound(v, 1)
        For c = 1 To Foi.L_NR_COL
            If IsError(v(r, c)) Then
                cel(c) = ""
            ElseIf IsDate(v(r, c)) And c = 1 Then
                cel(c) = Format$(v(r, c), "yyyy-mm-dd hh:nn:ss")
            Else
                cel(c) = Replace(Replace(Replace(CStr(v(r, c)), vbTab, " "), vbCr, " "), vbLf, " ")
            End If
        Next c
        linii(r) = Join(cel, vbTab)
    Next r
    dosar = Fisier.DosarDownloads() & "\Robot SAP Log arhiva"
    If Len(Dir$(dosar, vbDirectory)) = 0 Then MkDir dosar
    cale = dosar & "\Log_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    Capturi.ScrieText cale, Join(linii, vbCrLf)
    If Len(Dir$(cale)) = 0 Then Exit Sub
    If FileLen(cale) = 0 Then Exit Sub
    ws.Rows(prim & ":" & pana).Delete
    Scrie "Flux", "Log arhivat: " & (pana - prim + 1) & " randuri mai vechi in " & cale & " (raman ultimele " & LOG_RAMAN & ")"
Gata:
End Sub

' Noteaza o operatie lenta (secunde >= prag). Nu ridica niciodata erori.
Public Sub NotaLenta(ByVal ce As String, ByVal secunde As Double, Optional ByVal prag As Double = 0.3)
    On Error Resume Next
    If secunde < prag Then Exit Sub
    If Len(mLente) > 600 Then Exit Sub
    If Len(mLente) > 0 Then mLente = mLente & "; "
    mLente = mLente & ce & " " & Format$(secunde, "0.00") & " s"
End Sub

' Intoarce notele adunate de la ultimul apel si le sterge.
Public Function PreiaLente() As String
    PreiaLente = mLente
    mLente = ""
End Function

Public Sub Scrie(ByVal pas As String, Optional ByVal mesaj As String = "", Optional ByVal taste As String = "")
    Dim ws As Worksheet
    Dim r As Long
    Dim h As LongPtr
    Dim t0 As Double

    ' Jurnalul nu are voie sa ascunda eroarea reala a robotului,
    ' asa ca o problema de scriere aici este ignorata.
    On Error Resume Next

    t0 = Cronometru()
    Set ws = ThisWorkbook.Worksheets(Foi.FOAIE_LOG)
    If ws Is Nothing Then Exit Sub

    h = GetForegroundWindow()
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r <= Foi.RAND_CAP_LOG Then r = Foi.RAND_CAP_LOG + 1
    ws.Cells(r, 1).Resize(1, Foi.L_NR_COL).Value = _
        Array(Now, Setari.ProfilActivSigur(), ClasaFereastra(h), TitluFereastra(h), pas, taste, mesaj)
    ScrieInText pas, mesaj, taste
    NotaLenta "scriere in Log", Cronometru() - t0
End Sub

' v3.93: fiecare rand din Log se adauga pe loc si intr-un fisier text (unul pe zi), care ramane si cand Excel se
' blocheaza si e inchis din Task Manager (foaia Log nu mai apuca sa se salveze). Nu ridica niciodata erori.
Private Sub ScrieInText(ByVal pas As String, ByVal mesaj As String, ByVal taste As String)
    Dim f As Integer
    Dim zi As String, dosar As String

    On Error GoTo Gata
    zi = Format$(Now, "yyyymmdd")
    If InStr(1, mFisierText, "Log_zilnic_" & zi & ".txt", vbTextCompare) = 0 Then
        dosar = Fisier.DosarDownloads() & "\Robot SAP Log arhiva"
        If Len(Dir$(dosar, vbDirectory)) = 0 Then MkDir dosar
        mFisierText = dosar & "\Log_zilnic_" & zi & ".txt"
    End If
    f = FreeFile
    Open mFisierText For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & pas & vbTab & taste & vbTab & _
              Replace(Replace(Replace(mesaj, vbTab, " "), vbCr, " "), vbLf, " ")
    Close #f
    Exit Sub
Gata:
    On Error Resume Next
    If f > 0 Then Close #f
End Sub
