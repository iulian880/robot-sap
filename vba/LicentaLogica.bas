Attribute VB_Name = "LicentaLogica"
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
'  LicentaLogica - miezul blocarii pe calculator, DOAR logica pura:
'   - PRF cu cheie (ARX pe 32 de biti, portabil 32/64-bit si LibreOffice,
'     fara array-uri de octeti, fara LongLong),
'   - Cod calculator din componentele amprentei,
'   - generarea si verificarea cheii de activare.
'
'  Nu atinge foi, Windows sau Excel: se testeaza fara Excel
'  (tools/test_licenta.py). Partea cu foi, UI si citirea amprentei de pe
'  Windows e in modulul Licenta.
'
'  ATENTIE: nu e criptografie standard. E un descurajator - secretul se
'  poate scoate daca se sparge parola de cod VBA. Testat: determinist,
'  sensibil la secret si mesaj, fara coliziuni pe seturi mari.
' =====================================================================

Private Const ALFA As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567"

' Cod calculator din cele trei componente (serial volum, nume PC, MachineGuid).
Public Function CodCalculatorDin(ByVal volser As String, ByVal comp As String, ByVal guid As String) As String
    Dim baza As String

    baza = "RSAP1|" & UCase$(Trim$(volser)) & "|" & UCase$(Trim$(comp)) & "|" & UCase$(Trim$(guid))
    CodCalculatorDin = Grupe(Prf("cod-calculator-robot-sap", baza))
End Function

' Cheia de activare pentru un cod de calculator, cu secretul dat.
Public Function CheiePentru(ByVal secret As String, ByVal codMasina As String) As String
    CheiePentru = Grupe(Prf(secret, "activare|" & Normalizeaza(codMasina)))
End Function

Public Function VerificaPereche(ByVal secret As String, ByVal codMasina As String, ByVal cheie As String) As Boolean
    VerificaPereche = (Normalizeaza(cheie) = Normalizeaza(CheiePentru(secret, codMasina)))
End Function

' Litere/cifre Base32, majuscule, fara cratime sau spatii.
Public Function Normalizeaza(ByVal s As String) As String
    Dim i As Long, ch As String, r As String

    s = UCase$(Trim$(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(ALFA, ch) > 0 Then r = r & ch
    Next i
    Normalizeaza = r
End Function

' Grupe de 4 despartite prin "-": XXXX-XXXX-XXXX-XXXX
Public Function Grupe(ByVal s As String) As String
    Dim i As Long, r As String

    For i = 1 To Len(s)
        If i > 1 And (i - 1) Mod 4 = 0 Then r = r & "-"
        r = r & Mid$(s, i, 1)
    Next i
    Grupe = r
End Function

' =====================================================================
'  PRF: 16 caractere Base32 (80 de biti) din secret si mesaj.
' =====================================================================
Public Function Prf(ByVal secret As String, ByVal mesaj As String) As String
    Dim k0 As Long, k1 As Long, k2 As Long, k3 As Long
    Dim v0 As Long, v1 As Long, v2 As Long, v3 As Long
    Dim i As Long, n As Long, m As Long, r As Long

    CheiDinSecret secret, k0, k1, k2, k3
    v0 = k0 Xor &H736F6D65&
    v1 = k1 Xor &H646F7261&
    v2 = k2 Xor &H6C796765&
    v3 = k3 Xor &H74656462&

    n = Len(mesaj)
    i = 0
    Do While i < n
        m = BlocLong(mesaj, i, n)
        v3 = v3 Xor m
        Runda v0, v1, v2, v3
        Runda v0, v1, v2, v3
        v0 = v0 Xor m
        i = i + 4
    Loop
    v2 = v2 Xor n
    v2 = v2 Xor &HFF
    For r = 1 To 4
        Runda v0, v1, v2, v3
    Next r

    Prf = Base32_80(v0, v1, v2)
End Function

Private Sub CheiDinSecret(ByVal secret As String, ByRef k0 As Long, ByRef k1 As Long, ByRef k2 As Long, ByRef k3 As Long)
    Dim i As Long, b As Long, t As Long, r As Long

    k0 = &H243F6A88&: k1 = &H85A308D3&: k2 = &H13198A2E&: k3 = &H3707344&
    For i = 1 To Len(secret)
        b = AscW(Mid$(secret, i, 1)) And &HFF&
        k0 = Add32(k0 Xor b, &H9E3779B1&)
        k0 = RotL(k0, 7)
        t = k0: k0 = k1: k1 = k2: k2 = k3: k3 = t
    Next i
    For r = 1 To 4
        Runda k0, k1, k2, k3
    Next r
End Sub

Private Sub Runda(ByRef v0 As Long, ByRef v1 As Long, ByRef v2 As Long, ByRef v3 As Long)
    v0 = Add32(v0, v1): v1 = RotL(v1, 5):  v1 = v1 Xor v0: v0 = RotL(v0, 16)
    v2 = Add32(v2, v3): v3 = RotL(v3, 8):  v3 = v3 Xor v2
    v0 = Add32(v0, v3): v3 = RotL(v3, 7):  v3 = v3 Xor v0
    v2 = Add32(v2, v1): v1 = RotL(v1, 13): v1 = v1 Xor v2: v2 = RotL(v2, 16)
End Sub

' un Long big-endian din 4 octeti ai mesajului (ASCII) incepand de la poz
Private Function BlocLong(ByVal mesaj As String, ByVal poz As Long, ByVal n As Long) As Long
    Dim j As Long, val As Long, by As Long

    For j = 0 To 3
        by = 0
        If poz + j < n Then by = AscW(Mid$(mesaj, poz + j + 1, 1)) And &HFF&
        val = ShL(val, 8) Or by
    Next j
    BlocLong = val
End Function

' 10 octeti (v0,v1, primii 2 din v2) -> 16 caractere Base32
Private Function Base32_80(ByVal v0 As Long, ByVal v1 As Long, ByVal v2 As Long) As String
    Dim i As Long, biti As Long, idx As Long
    Dim buf As Double, q As Double, putere As Double
    Dim r As String

    For i = 0 To 9
        buf = buf * 256 + OctetDin(v0, v1, v2, i)
        biti = biti + 8
        Do While biti >= 5
            biti = biti - 5
            putere = 2 ^ biti
            q = Int(buf / putere)
            idx = CLng(q) And &H1F&
            r = r & Mid$(ALFA, idx + 1, 1)
            buf = buf - q * putere
        Loop
    Next i
    If biti > 0 Then
        idx = (CLng(Int(buf * (2 ^ (5 - biti))))) And &H1F&
        r = r & Mid$(ALFA, idx + 1, 1)
    End If
    Base32_80 = r
End Function

' octetul idx (0..9, big-endian) din v0|v1|v2
Private Function OctetDin(ByVal v0 As Long, ByVal v1 As Long, ByVal v2 As Long, ByVal idx As Long) As Long
    Dim w As Long, poz As Long

    If idx < 4 Then
        w = v0: poz = idx
    ElseIf idx < 8 Then
        w = v1: poz = idx - 4
    Else
        w = v2: poz = idx - 8
    End If
    OctetDin = ShR(w, 24 - poz * 8) And &HFF&
End Function

' ---- aritmetica pe 32 de biti, portabila (doar Long) ----
Private Function RotL(ByVal x As Long, ByVal n As Long) As Long
    RotL = ShL(x, n) Or ShR(x, 32 - n)
End Function

Private Function ShL(ByVal x As Long, ByVal n As Long) As Long
    Dim i As Long, b30 As Boolean

    ShL = x
    For i = 1 To n
        b30 = (ShL And &H40000000&) <> 0
        ShL = (ShL And &H3FFFFFFF&)
        ShL = ShL + ShL
        If b30 Then ShL = ShL Or &H80000000&
    Next i
End Function

Private Function ShR(ByVal x As Long, ByVal n As Long) As Long
    Dim i As Long

    ShR = x
    For i = 1 To n
        If (ShR And &H80000000&) <> 0 Then
            ShR = (ShR And &H7FFFFFFF&) \ 2
            ShR = ShR Or &H40000000&
        Else
            ShR = ShR \ 2
        End If
    Next i
End Function

Private Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Add32 = ToLong(ToU(a) + ToU(b))
End Function

Private Function ToU(ByVal a As Long) As Double
    ToU = a
    If a < 0 Then ToU = ToU + 4294967296#
End Function

Private Function ToLong(ByVal d As Double) As Long
    d = d - 4294967296# * Int(d / 4294967296#)
    If d >= 2147483648# Then d = d - 4294967296#
    ToLong = CLng(d)
End Function
