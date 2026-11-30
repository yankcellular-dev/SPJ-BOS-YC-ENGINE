Attribute VB_Name = "ModTahap"
Option Explicit

' ===== KONFIGURASI =====
Private Const BARIS_MULAI As Long = 217
Private Const BARIS_SELESAI As Long = 1227
Private Const KOL_URAIAN As Long = 4        ' D
Private Const KOL_J As Long = 10            ' J
Private Const KOL_K As Long = 11            ' K
Private Const KOL_L As Long = 12            ' L
Private Const KOL_M As Long = 13            ' M
Private Const KOL_BULAN As Long = 15        ' O
Private Const KOL_JENIS As Long = 16        ' P
Private Const TEKS_BHP As String = "BAHAN HABIS PAKAI"
Private Const LIST_KOL As Long = 81        ' kolom CC (disembunyikan)
Private Const LIST_AWAL As Long = 3
Private Const LIST_AKHIR As Long = 2002
Private Const LU_HEADER_MULAI As Long = 217   ' baris header pertama di TAHAP
Private Const BATAS_1_LEMBAR As Long = 60   ' jumlah baris terlihat maksimal agar muat 1 lembar

Private gNilaiLama As Object
Private gSimpanCalc As XlCalculation
Private gSimpanScreen As Boolean
Private gSimpanEvents As Boolean
Private gDepth As Long
Private gNamaRefresh As String
Private gJadwalRefresh As Date



Public Function IsSheetTahap(ByVal sh As Worksheet) As Boolean
    IsSheetTahap = (sh.Name = "TAHAP I" Or sh.Name = "TAHAP II")
End Function

Private Function WarnaUngu() As Long
    WarnaUngu = RGB(234, 226, 246)
End Function

' ---------- Mode cepat ----------
Private Sub MulaiCepat()
    If gDepth = 0 Then
        gSimpanCalc = Application.Calculation
        gSimpanScreen = True
        gSimpanEvents = True
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    End If
    gDepth = gDepth + 1
End Sub

Private Sub SelesaiCepat()
    gDepth = gDepth - 1
    If gDepth <= 0 Then
        gDepth = 0
        Application.Calculation = gSimpanCalc
        Application.EnableEvents = gSimpanEvents
        Application.ScreenUpdating = gSimpanScreen
    End If
End Sub

' =========================================================
' Pencatat nilai sebelum diubah (untuk pembatalan)
' =========================================================
Public Sub TahapCatatSebelum(ByVal sh As Worksheet, ByVal Target As Range)
    If Not IsSheetTahap(sh) Then Exit Sub
    If Target.Cells.count <> 1 Then Exit Sub
    If gNilaiLama Is Nothing Then Set gNilaiLama = CreateObject("Scripting.Dictionary")
    gNilaiLama(sh.Name & "!" & Target.Address(False, False)) = CStr(Target.Value)
End Sub

' =========================================================
' Dipanggil dari Worksheet_Change (TAHAP I & II)
' =========================================================
Public Sub TahapBlokChange(ByVal sh As Worksheet, ByVal Target As Range)
    Dim c As Range
    Dim r As Long, kolom As Long
    Dim wasProtected As Boolean

    If Not IsSheetTahap(sh) Then Exit Sub
    If Not AdaKolomPantau(Target) Then Exit Sub

    MulaiCepat
    On Error GoTo ErrHandler

    wasProtected = sh.ProtectContents
    If wasProtected Then
        If Not BukaSheetAman(sh) Then
            MsgBox "Sheet " & sh.Name & " tidak bisa dibuka. Perubahan dibatalkan.", vbExclamation, "Proteksi"
            GoTo selesai
        End If
    End If

    For Each c In Target.Cells
        r = c.Row
        kolom = c.Column
        If r >= BARIS_MULAI And r <= BARIS_SELESAI Then
            If IsHeaderRow(sh, r) Then
                If kolom = KOL_BULAN Or kolom = KOL_JENIS Then ProsesHeader sh, c, r, kolom
                WarnaiBlok sh, r
            ElseIf IsItemRow(sh, r) Then
                If kolom = KOL_BULAN Or kolom = KOL_JENIS Then ProsesItemOP sh, c, r
                If kolom = KOL_URAIAN Or kolom = KOL_J Or kolom = KOL_K Or kolom = KOL_L Then IsiBarisItem sh, r
                WarnaiBaris sh, r
            End If
        End If
    Next c

    If wasProtected Then KunciSheetAman sh

selesai:
    SelesaiCepat
    Exit Sub

ErrHandler:
    MsgBox "Error di " & sh.Name & " baris " & r & ": " & Err.Description, vbCritical, "TahapBlokChange"
    If wasProtected Then
        On Error Resume Next
        KunciSheetAman sh
        On Error GoTo 0
    End If
    Resume selesai
End Sub

Private Function AdaKolomPantau(ByVal Target As Range) As Boolean
    Dim rng As Range
    Set rng = Application.Intersect(Target, _
        Union(Range(Cells(BARIS_MULAI, KOL_URAIAN), Cells(BARIS_SELESAI, KOL_L)), _
              Range(Cells(BARIS_MULAI, KOL_BULAN), Cells(BARIS_SELESAI, KOL_JENIS))))
    AdaKolomPantau = Not rng Is Nothing
End Function

' =========================================================
' Struktur blok: header, judul, dan item (dicari dari sheet, bukan angka tetap)
' =========================================================
' Header = baris yang kolom A atau D berisi rumus menu8!
Private Function IsHeaderRow(ByVal sh As Worksheet, ByVal r As Long) As Boolean
    If r < BARIS_MULAI Or r > BARIS_SELESAI Then Exit Function
    IsHeaderRow = (InStr(1, sh.Cells(r, 1).Formula, "menu8!", vbTextCompare) > 0) Or _
                  (InStr(1, sh.Cells(r, KOL_URAIAN).Formula, "menu8!", vbTextCompare) > 0)
End Function

Private Function IsLabelRow(ByVal sh As Worksheet, ByVal r As Long) As Boolean
    Dim fa As String, fd As String
    fa = sh.Cells(r, 1).Formula
    fd = sh.Cells(r, KOL_URAIAN).Formula
    IsLabelRow = (Left$(fa, 2) = "=""") Or _
                 (Left$(fd, 8) = "=""Total ") Or _
                 (Left$(fd, 7) = "=""Upah ")
End Function

' Header terdekat di atas baris r (0 jika tidak ada)
Private Function HeaderUntuk(ByVal sh As Worksheet, ByVal r As Long) As Long
    Dim x As Long
    For x = r - 1 To BARIS_MULAI Step -1
        If IsHeaderRow(sh, x) Then
            HeaderUntuk = x
            Exit Function
        End If
    Next x
End Function

' Header berikutnya di bawah h (atau batas akhir + 1)
Private Function NextHeader(ByVal sh As Worksheet, ByVal h As Long) As Long
    Dim x As Long
    For x = h + 1 To BARIS_SELESAI
        If IsHeaderRow(sh, x) Then
            NextHeader = x
            Exit Function
        End If
    Next x
    NextHeader = BARIS_SELESAI + 1
End Function

' Item = baris di bawah header, bukan header, bukan judul/subtotal
Private Function IsItemRow(ByVal sh As Worksheet, ByVal r As Long) As Boolean
    If r < BARIS_MULAI Or r > BARIS_SELESAI Then Exit Function
    If IsHeaderRow(sh, r) Then Exit Function
    If IsLabelRow(sh, r) Then Exit Function
    IsItemRow = (HeaderUntuk(sh, r) > 0)
End Function
Private Function TerisiBaris(ByVal sh As Worksheet, ByVal r As Long) As Boolean
    TerisiBaris = (Len(Trim$(CStr(sh.Cells(r, KOL_URAIAN).Value))) > 0)
End Function

Private Function BlokPunyaIsi(ByVal sh As Worksheet, ByVal h As Long) As Boolean
    Dim r As Long, nxt As Long
    nxt = NextHeader(sh, h)
    For r = h + 1 To nxt - 1
        If IsItemRow(sh, r) Then
            If TerisiBaris(sh, r) Then
                BlokPunyaIsi = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Function NilaiHeader(ByVal sh As Worksheet, ByVal h As Long, ByVal kolom As Long) As String
    NilaiHeader = Trim$(CStr(sh.Cells(h, kolom).Value))
End Function



Private Sub IsiSeluruhBlok(ByVal sh As Worksheet, ByVal h As Long, ByVal kolom As Long)
    Dim nilai As String, nxt As Long, r As Long

    nilai = NilaiHeader(sh, h, kolom)
    If Len(nilai) = 0 Then Exit Sub

    nxt = NextHeader(sh, h)
    For r = h + 1 To nxt - 1
        If IsLabelRow(sh, r) Then
            If Len(Trim$(CStr(sh.Cells(r, 1).Value))) > 0 Then
                If CStr(sh.Cells(r, kolom).Value) <> nilai Then sh.Cells(r, kolom).Value = nilai
            End If
        ElseIf IsItemRow(sh, r) Then
            If TerisiBaris(sh, r) Then
                If CStr(sh.Cells(r, kolom).Value) <> nilai Then sh.Cells(r, kolom).Value = nilai
            End If
        End If
    Next r
End Sub
Private Sub ProsesHeader(ByVal sh As Worksheet, ByVal c As Range, ByVal h As Long, ByVal kolom As Long)
    Dim namaKolom As String

        If Len(Trim$(CStr(c.Value))) = 0 Then
        KosongkanBlok sh, h, kolom
        Exit Sub
    End If

    namaKolom = IIf(kolom = KOL_BULAN, "bulan", "jenis")

    If Not BlokPunyaIsi(sh, h) Then
        MsgBox "Blok di " & JudulBlok(sh, h) & " belum punya isi uraian di kolom D." & vbCrLf & _
               "Isi dulu baris item-nya, baru pilih " & namaKolom & ".", vbExclamation, "Uraian kosong"
        KembalikanNilai sh, c
        Exit Sub
    End If

    IsiSeluruhBlok sh, h, kolom
End Sub

Private Sub ProsesItemOP(ByVal sh As Worksheet, ByVal c As Range, ByVal r As Long)
    Dim h As Long, namaKolom As String

    If Len(Trim$(CStr(c.Value))) = 0 Then Exit Sub

    If Not TerisiBaris(sh, r) Then
        h = HeaderUntuk(sh, r)
        namaKolom = IIf(c.Column = KOL_BULAN, "bulan", "jenis")
        MsgBox "Baris " & r & " di blok " & JudulBlok(sh, h) & " belum punya uraian di kolom D." & vbCrLf & _
               "Isi dulu uraiannya, baru pilih " & namaKolom & ".", vbExclamation, "Uraian kosong"
        KembalikanNilai sh, c
    End If
End Sub

' Item diisi/ditambah -> O dan P ikut dari header blok (hanya jika masih kosong)
Private Sub IsiBarisItem(ByVal sh As Worksheet, ByVal r As Long)
    Dim h As Long, nilaiO As String, nilaiP As String

    If Not TerisiBaris(sh, r) Then Exit Sub
    h = HeaderUntuk(sh, r)
    If h = 0 Then Exit Sub

    nilaiO = NilaiHeader(sh, h, KOL_BULAN)
    nilaiP = NilaiHeader(sh, h, KOL_JENIS)

    If Len(Trim$(CStr(sh.Cells(r, KOL_BULAN).Value))) = 0 And Len(nilaiO) > 0 Then
        sh.Cells(r, KOL_BULAN).Value = nilaiO
    End If
    If Len(Trim$(CStr(sh.Cells(r, KOL_JENIS).Value))) = 0 And Len(nilaiP) > 0 Then
        sh.Cells(r, KOL_JENIS).Value = nilaiP
    End If
End Sub

' ---------- Warna ----------
' Ungu dari D sampai M, dan O sampai P (N dilewati), jika baris ada isinya dan P = BAHAN HABIS PAKAI
Private Sub WarnaiBaris(ByVal sh As Worksheet, ByVal r As Long)
    Dim adaIsi As Boolean, adaBHP As Boolean

    If Not IsItemRow(sh, r) Then Exit Sub

    adaIsi = TerisiBaris(sh, r)
    adaBHP = (UCase$(Trim$(CStr(sh.Cells(r, KOL_JENIS).Value))) = TEKS_BHP)

    If adaIsi And adaBHP Then
        sh.Range(sh.Cells(r, KOL_URAIAN), sh.Cells(r, KOL_M)).Interior.Color = WarnaUngu()
        sh.Range(sh.Cells(r, KOL_BULAN), sh.Cells(r, KOL_JENIS)).Interior.Color = WarnaUngu()
    Else
        BersihkanUngu sh.Range(sh.Cells(r, KOL_URAIAN), sh.Cells(r, KOL_M))
        BersihkanUngu sh.Range(sh.Cells(r, KOL_BULAN), sh.Cells(r, KOL_JENIS))
    End If
End Sub

Private Sub WarnaiBlok(ByVal sh As Worksheet, ByVal h As Long)
    Dim r As Long, nxt As Long
    nxt = NextHeader(sh, h)
    For r = h + 1 To nxt - 1
        WarnaiBaris sh, r
    Next r
End Sub

Private Sub BersihkanUngu(ByVal rng As Range)
    Dim c As Range
    For Each c In rng.Cells
        If c.Interior.Color = WarnaUngu() Then c.Interior.Pattern = xlNone
    Next c
End Sub

Private Sub KembalikanNilai(ByVal sh As Worksheet, ByVal c As Range)
    Dim kunci As String, nilai As String
    kunci = sh.Name & "!" & c.Address(False, False)
    nilai = ""
    If Not gNilaiLama Is Nothing Then
        If gNilaiLama.Exists(kunci) Then nilai = gNilaiLama(kunci)
    End If
    c.Value = nilai
End Sub

' =========================================================
' Jalankan SEKALI dari menu Macro: warnai semua baris di TAHAP I dan II
' =========================================================
Public Sub PasangWarnaBHP()
    Dim namaSheet As Variant
    Dim sh As Worksheet
    Dim r As Long
    Dim wasProtected As Boolean

    MulaiCepat
    On Error GoTo ErrHandler

    For Each namaSheet In Array("TAHAP I", "TAHAP II")
        Set sh = ThisWorkbook.Worksheets(namaSheet)

        wasProtected = sh.ProtectContents
        If wasProtected Then
            If Not BukaSheetAman(sh) Then GoTo LanjutSheet
        End If

        For r = BARIS_MULAI To BARIS_SELESAI
            If Not IsHeaderRow(sh, r) Then WarnaiBaris sh, r
        Next r

        If wasProtected Then KunciSheetAman sh
LanjutSheet:
    Next namaSheet

selesai:
    SelesaiCepat
    MsgBox "Warna ungu sudah dipasang di TAHAP I dan TAHAP II.", vbInformation, "PasangWarnaBHP"
    Exit Sub

ErrHandler:
    MsgBox "Gagal: " & Err.Description & " (error " & Err.Number & ")", vbCritical, "PasangWarnaBHP"
    Resume selesai
End Sub

' =========================================================
' Reset status Excel bila macro pernah berhenti di tengah
' =========================================================
Public Sub ResetExcel()
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Status Excel sudah di-reset: event aktif, layar aktif, kalkulasi otomatis.", vbInformation, "ResetExcel"
End Sub


Private Function JudulBlok(ByVal sh As Worksheet, ByVal h As Long) As String
    Dim t As String

    t = Trim$(CStr(sh.Cells(h, KOL_URAIAN).Value))          ' D header (blok 527 ke bawah)
    If Len(t) = 0 Or t = "-" Then
        t = Trim$(CStr(sh.Cells(h, 1).Value))               ' A header (blok 217 sampai 496)
    End If
    If Len(t) = 0 Or t = "-" Then
        t = "baris " & h                                    ' belum dinamai di menu8
    End If

    JudulBlok = t
End Function
Public Sub PerbaikiKunciItem()
    Dim namaSheet As Variant
    Dim sh As Worksheet
    Dim r As Long, i As Long, jumlah As Long
    Dim wasProtected As Boolean
    Dim arr As Variant
    Dim f As String, awalan As String, bulanLit As String
    Dim posAkhir As Long

    MulaiCepat
    On Error GoTo ErrHandler

    For Each namaSheet In Array("TAHAP I", "TAHAP II")
        Set sh = ThisWorkbook.Worksheets(namaSheet)

        wasProtected = sh.ProtectContents
        If wasProtected Then
            If Not BukaSheetAman(sh) Then GoTo LanjutSheet
        End If

        For r = BARIS_MULAI To 1226
            If IsItemRow(sh, r) Then
                awalan = "=IF(O" & r & "="""
                arr = sh.Range(sh.Cells(r, 1), sh.Cells(r, 120)).Formula

                For i = 1 To 120
                    f = CStr(arr(1, i))
                    If Left$(f, Len(awalan)) = awalan And InStr(f, "B" & r) > 0 Then
                        ' ambil literal bulan, misal TUNAI SEPTEMBER
                        posAkhir = InStr(Len(awalan) + 1, f, """")
                        If posAkhir > 0 Then
                            bulanLit = Mid$(f, Len(awalan) + 1, posAkhir - Len(awalan) - 1)
                            sh.Cells(r, i).Formula = "=IF(O" & r & "=""" & bulanLit & """,IF(D" & r & "<>"""",D" & r & ",""""),"""")"
                            jumlah = jumlah + 1
                        End If
                    End If
                Next i
            End If
        Next r

        If wasProtected Then KunciSheetAman sh
LanjutSheet:
    Next namaSheet

selesai:
    SelesaiCepat
    MsgBox jumlah & " rumus kunci item diperbarui (semua bulan).", vbInformation, "PerbaikiKunciItem"
    Exit Sub

ErrHandler:
    MsgBox "Gagal: " & Err.Description & " (error " & Err.Number & ")", vbCritical, "PerbaikiKunciItem"
    Resume selesai
End Sub
Public Sub PerbaikiHelperBlok()
    Dim namaSheet As Variant
    Dim sh As Worksheet
    Dim r As Long, i As Long, h As Long, jumlah As Long, posAkhir As Long
    Dim wasProtected As Boolean
    Dim arr As Variant
    Dim f As String, f2 As String, awalan As String, m As String
    Dim keyExpr As String, keyF As String, valF As String, alamatKey As String
    Dim q As String

    q = Chr(34)
    MulaiCepat
    On Error GoTo ErrHandler

    For Each namaSheet In Array("TAHAP I", "TAHAP II")
        Set sh = ThisWorkbook.Worksheets(namaSheet)

        wasProtected = sh.ProtectContents
        If wasProtected Then
            If Not BukaSheetAman(sh) Then GoTo LanjutSheet
        End If

        For r = BARIS_MULAI To 1226
            If Not IsHeaderRow(sh, r) Then
                h = HeaderUntuk(sh, r)
                If h > 0 Then
                    If IsLabelRow(sh, r) Then
                        keyExpr = "A" & r
                    Else
                        keyExpr = "IF(D" & r & "<>" & q & q & ",D" & r & "," & q & q & ")"
                    End If

                    arr = sh.Range(sh.Cells(r, 1), sh.Cells(r, 120)).Formula
                    awalan = "=IF(O" & r & "=" & q

                    For i = 1 To 119
                        f = CStr(arr(1, i))
                        If Left$(f, Len(awalan)) = awalan Then
                            f2 = CStr(arr(1, i + 1))
                            If Left$(f2, 8) = "=IF(AND(" Then
                                posAkhir = InStr(Len(awalan) + 1, f, q)
                                If posAkhir > 0 Then
                                    m = Mid$(f, Len(awalan) + 1, posAkhir - Len(awalan) - 1)

                                    keyF = "=IF(IF(O" & r & "<>" & q & q & ",O" & r & ",O" & h & ")=" & q & m & q & _
                                           "," & keyExpr & "," & q & q & ")"
                                    alamatKey = sh.Cells(r, i).Address(False, False)
                                    valF = "=IF(" & alamatKey & "=" & q & q & "," & q & q & _
                                           ",IF(M" & r & "<>" & q & q & ",M" & r & ",L" & r & "))"

                                    sh.Cells(r, i).Formula = keyF
                                    sh.Cells(r, i + 1).Formula = valF
                                    jumlah = jumlah + 1
                                End If
                            End If
                        End If
                    Next i
                End If
            End If
        Next r

        If wasProtected Then KunciSheetAman sh
LanjutSheet:
    Next namaSheet

selesai:
    SelesaiCepat
    MsgBox jumlah & " pasang helper diperbarui (semua bulan, judul dan sub-judul).", vbInformation, "PerbaikiHelperBlok"
    Exit Sub

ErrHandler:
    MsgBox "Gagal: " & Err.Description & " (error " & Err.Number & ")", vbCritical, "PerbaikiHelperBlok"
    Resume selesai
End Sub

Private Function AmbilGate(ByVal f As String, ByVal posO As Long) As Long
    Dim p As Long, s As String
    p = posO + 4                       ' posisi digit setelah "IF(O"
    Do While p <= Len(f)
        If Mid$(f, p, 1) Like "#" Then
            s = s & Mid$(f, p, 1)
            p = p + 1
        Else
            Exit Do
        End If
    Loop
    If Len(s) > 0 Then AmbilGate = CLng(s)
End Function

Public Sub PerbaikiKunciCA()
    Dim namaSheet As Variant
    Dim sh As Worksheet
    Dim r As Long, i As Long, g As Long, old As Long, posO As Long, jumlah As Long
    Dim wasProtected As Boolean
    Dim arr As Variant
    Dim f As String, baru As String, m As String
    Dim p1 As Long, p2 As Long

    MulaiCepat
    On Error GoTo ErrHandler

    For Each namaSheet In Array("TAHAP I", "TAHAP II")
        Set sh = ThisWorkbook.Worksheets(namaSheet)

        wasProtected = sh.ProtectContents
        If wasProtected Then
            If Not BukaSheetAman(sh) Then GoTo LanjutSheet
        End If

        For r = 527 To 1226
            If Not IsHeaderRow(sh, r) Then
                If IsLabelRow(sh, r) Then
                    g = HeaderUntuk(sh, r)
                Else
                    g = r
                End If

                If g > 0 Then
                    arr = sh.Range(sh.Cells(r, 1), sh.Cells(r, 120)).Formula
                    For i = 1 To 120
                        f = CStr(arr(1, i))
                        posO = InStr(1, f, "IF(O", vbBinaryCompare)
                        If posO > 0 Then
                            old = AmbilGate(f, posO)
                            If old > 0 Then
                                If InStr(1, f, "C" & r & "<>", vbBinaryCompare) > 0 Then
                                    ' Rumus kunci: C lalu A (D dan B tidak dipakai)
                                    p1 = InStr(1, f, "=""", vbBinaryCompare) + 2
                                    p2 = InStr(p1, f, """", vbBinaryCompare)
                                    m = Mid$(f, p1, p2 - p1)
                                    baru = "=IF(O" & g & "=""" & m & """,IF(C" & r & "<>"""",C" & r & _
                                           ",IF(A" & r & "<>"""",A" & r & ","""")),"""")"
                                Else
                                    ' Rumus nilai: cukup ganti gate bulan
                                    baru = Replace(f, "IF(O" & old & "=", "IF(O" & g & "=")
                                End If

                                If baru <> f Then
                                    sh.Cells(r, i).Formula = baru
                                    jumlah = jumlah + 1
                                End If
                            End If
                        End If
                    Next i
                End If
            End If
        Next r

        If wasProtected Then KunciSheetAman sh
LanjutSheet:
    Next namaSheet

selesai:
    SelesaiCepat
    MsgBox jumlah & " rumus helper diperbarui (kunci dari A dan C, bulan dari header).", vbInformation, "PerbaikiKunciCA"
    Exit Sub

ErrHandler:
    MsgBox "Gagal: " & Err.Description & " (error " & Err.Number & ")", vbCritical, "PerbaikiKunciCA"
    Resume selesai
End Sub
Public Sub CariHebelDiUFeb()
    Dim ws As Worksheet, c As Range, hasil As String, n As Long

    Set ws = ThisWorkbook.Worksheets("U-feb")
    For Each c In ws.UsedRange.Cells
        If InStr(1, CStr(c.text), "hebel", vbTextCompare) > 0 Then
            n = n + 1
            If n <= 15 Then
                hasil = hasil & c.Address(False, False) & " | teks: " & Left$(CStr(c.text), 40) & _
                        " | rumus: " & Left$(IIf(c.HasFormula, c.Formula, "(nilai tetap)"), 90) & vbCrLf
            End If
        End If
    Next c

    If n = 0 Then
        MsgBox "Tidak ada sel di U-feb yang berisi 'hebel'.", vbInformation, "CariHebel"
    Else
        MsgBox "Ditemukan " & n & " sel. Berikut contohnya:" & vbCrLf & vbCrLf & hasil, vbInformation, "CariHebel"
    End If
End Sub
' Bulan dari nama sheet: U-jan -> TUNAI JANUARI, U-feb -> TUNAI FEBRUARI, dst.
Private Function BulanDariNamaSheet(ByVal namaSheet As String) As String
    Dim kode As String
    kode = LCase$(Mid$(namaSheet, 3))      ' "U-jan" -> "jan"
    Select Case kode
        Case "jan": BulanDariNamaSheet = "TUNAI JANUARI"
        Case "feb": BulanDariNamaSheet = "TUNAI FEBRUARI"
        Case "mar": BulanDariNamaSheet = "TUNAI MARET"
        Case "apr": BulanDariNamaSheet = "TUNAI APRIL"
        Case "mei": BulanDariNamaSheet = "TUNAI MEI"
        Case "jun": BulanDariNamaSheet = "TUNAI JUNI"
        Case "jul": BulanDariNamaSheet = "TUNAI JULI"
        Case "ags": BulanDariNamaSheet = "TUNAI AGUSTUS"
        Case "sep": BulanDariNamaSheet = "TUNAI SEPTEMBER"
        Case "okt": BulanDariNamaSheet = "TUNAI OKTOBER"
        Case "nov": BulanDariNamaSheet = "TUNAI NOVEMBER"
        Case "des": BulanDariNamaSheet = "TUNAI DESEMBER"
        Case Else: BulanDariNamaSheet = ""
    End Select
End Function
Private Function SafeNilai(ByVal sws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    On Error Resume Next
    SafeNilai = CStr(sws.Cells(r, c).Value)
    If Err.Number <> 0 Then SafeNilai = "": Err.Clear
    On Error GoTo 0
End Function

Private Function SafeRumus(ByVal sws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    On Error Resume Next
    SafeRumus = CStr(sws.Cells(r, c).Formula)
    If Err.Number <> 0 Then SafeRumus = "": Err.Clear
    On Error GoTo 0
End Function

Public Sub DiagSaringan_UJan()
    Dim bulan As String, nama As Variant, sws As Worksheet
    Dim r As Long, k As String, mo As String, curMo As String
    Dim af As String, df As String, rowO As String
    Dim adaKunci As Long, cocokBulan As Long, sudahDipakai As Long, lolos As Long
    Dim usedDict As Object, pesan As String

    bulan = BulanDariNamaSheet("U-feb")
    pesan = "Bulan dicari: [" & bulan & "]" & vbCrLf

    Set usedDict = CreateObject("Scripting.Dictionary")
    For r = 3 To 52
        k = UCase$(Trim$(CStr(ThisWorkbook.Worksheets("U-jan").Cells(r, 6).text)))
        If Len(k) > 0 Then usedDict(k) = True
    Next r
    pesan = pesan & "Uraian terpakai di F3:F52: " & usedDict.count & vbCrLf

    For Each nama In Array("TAHAP I", "TAHAP II")
        Set sws = ThisWorkbook.Worksheets(CStr(nama))
        adaKunci = 0: cocokBulan = 0: sudahDipakai = 0: lolos = 0: curMo = ""

        For r = 12 To 1254
            af = SafeRumus(sws, r, 1)
            df = SafeRumus(sws, r, 4)
            rowO = UCase$(Trim$(SafeNilai(sws, r, 15)))
            If InStr(1, af, "menu8!", vbTextCompare) > 0 Or InStr(1, df, "menu8!", vbTextCompare) > 0 Then curMo = rowO

            k = Trim$(SafeNilai(sws, r, 3))
            If Len(k) = 0 And Left$(af, 2) = "=""" Then k = Trim$(SafeNilai(sws, r, 1))
            If Len(k) = 0 Then GoTo Lewati
            adaKunci = adaKunci + 1

            mo = rowO
            If Len(mo) = 0 Then mo = curMo
            If mo <> bulan Then GoTo Lewati
            cocokBulan = cocokBulan + 1

            If usedDict.Exists(UCase$(k)) Then sudahDipakai = sudahDipakai + 1 Else lolos = lolos + 1
Lewati:
        Next r

        pesan = pesan & nama & ": punya kunci=" & adaKunci & ", bulan cocok=" & cocokBulan & _
                ", sudah dipakai=" & sudahDipakai & ", lolos=" & lolos & vbCrLf
    Next nama

    MsgBox pesan, vbInformation, "DiagSaringan_UJan"
End Sub
Public Sub SiapkanUraianSemuaU()
    Dim s As Variant, hasil As String
    For Each s In ListSheetU()
        hasil = hasil & SiapkanUraianSatuSheet(ThisWorkbook.Worksheets(CStr(s))) & vbCrLf
    Next s
    MsgBox hasil, vbInformation, "Siapkan uraian"
End Sub
Public Function SiapkanUraianSatuSheet(ByVal wsU As Worksheet) As String
    Dim bulan As String, bulanRow As String, wasProt As Boolean
    Dim usedDict As Object, seenDict As Object, allKeys As Object
    Dim nama As Variant, sws As Worksheet
    Dim items() As String
    Dim n As Long, i As Long, r As Long, dr As Long, bersih As Long
    Dim k As String, kn As String, aVal As String, cVal As String, nomS As String, sub1 As String

    On Error GoTo Gagal

    bulan = BulanDariNamaSheet(wsU.Name)
    
    If Len(bulan) = 0 Then
        SiapkanUraianSatuSheet = wsU.Name & ": nama sheet bukan U-xxx, dilewati"
        Exit Function
    End If

    ' 1. Uraian yang sudah dipilih di kolom F sheet ini
    ' Hitung dulu: dipanggil dari Worksheet_Change saat kalkulasi masih manual,
    ' sehingga rumus F yang baru ditulis belum punya nilai
    wsU.Range("F3:F52").Calculate
    Set usedDict = CreateObject("Scripting.Dictionary")
    For r = 3 To 52
        kn = NormKey(CStr(wsU.Cells(r, 6).text))
        If Len(kn) > 0 Then usedDict(kn) = True
    Next r

    ' 2. Kumpulkan uraian dari TAHAP I dan TAHAP II
    
    Set allKeys = CreateObject("Scripting.Dictionary")
    Dim anyKeys As Object
    Set anyKeys = CreateObject("Scripting.Dictionary")
    
    Set seenDict = CreateObject("Scripting.Dictionary")
    ReDim items(1 To 500)
    n = 0

    For Each nama In Array("TAHAP I", "TAHAP II")
        Set sws = ThisWorkbook.Worksheets(CStr(nama))
        For r = 12 To 1254
        
            bulanRow = BulanBarisDropdown(sws, r)
            
            If Len(bulanRow) = 0 Then GoTo Lewati

            ' Jika O digabung dengan baris bawah, judul dan nominal ada di baris bawah
            dr = r
            If IsPasanganMergeBawah(sws, r + 1) Then dr = r + 1

            aVal = Trim$(SafeNilai(sws, dr, 1))
            cVal = Trim$(SafeNilai(sws, dr, 3))
            ' Judul: kolom A jika berupa teks, selain itu kolom C
            If Len(aVal) > 0 And Not IsNumeric(aVal) Then
                k = aVal
            Else
                k = cVal
            End If
            kn = NormKey(k)
            If Len(kn) = 0 Then GoTo Lewati
            If kn Like "0 *" Then GoTo Lewati          ' placeholder dari rumus kosong

            ' Judul induk: label yang diikuti baris bernomor
            If Len(aVal) > 0 And Not IsNumeric(aVal) Then
                sub1 = Trim$(SafeNilai(sws, dr + 1, 1))
                If Len(sub1) > 0 And IsNumeric(sub1) Then GoTo Lewati
            End If

            anyKeys(kn) = True
            allKeys(kn & "|" & bulanRow) = True
            
            If bulanRow <> bulan Then GoTo Lewati

            ' Nominal: kolom L baris judul wajib > 0
            nomS = SafeNilai(sws, dr, 12)
            If Not IsNumeric(nomS) Then GoTo Lewati
            If val(nomS) <= 0 Then GoTo Lewati

            If usedDict.Exists(kn) Or seenDict.Exists(kn) Then GoTo Lewati

            seenDict(kn) = True
            If n < 500 Then
                n = n + 1
                items(n) = k
            End If
Lewati:
        Next r
    Next nama

    ' 3. Buka proteksi, kosongkan F yang pindah bulan, lalu tulis daftar
    wasProt = wsU.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(wsU) Then Err.Raise vbObjectError + 1, , "proteksi tidak bisa dibuka"
    End If

    For r = 3 To 52
        kn = NormKey(CStr(wsU.Cells(r, 6).text))
        If Len(kn) > 0 Then
        
            If anyKeys.Exists(kn) Then
                If Not allKeys.Exists(kn & "|" & bulan) Then
                    wsU.Cells(r, 6).ClearContents
                    bersih = bersih + 1
                End If
            End If
            
        End If
    Next r

    wsU.Range("CC3:CC500").ClearContents
    For i = 1 To n
        wsU.Cells(2 + i, 81).Value = items(i)
    Next i

    wsU.Range("F3:F52").Validation.Delete
    wsU.Range("F3:F52").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
        Formula1:="=$CC$3:$CC$500"

    If wasProt Then KunciSheetAman wsU

    SiapkanUraianSatuSheet = wsU.Name & ": " & n & " uraian (" & bulan & "), " & _
                             bersih & " dikosongkan karena pindah bulan"
    Exit Function

Gagal:
    On Error Resume Next
    If wasProt Then KunciSheetAman wsU
    SiapkanUraianSatuSheet = wsU.Name & ": GAGAL - " & Err.Description
End Function

Private Function IsPasanganMergeBawah(ws As Worksheet, ByVal rowBawah As Long) As Boolean
    Dim ma As Range
    On Error Resume Next
    Set ma = ws.Cells(rowBawah - 1, 15).mergeArea
    On Error GoTo 0
    If ma Is Nothing Then Exit Function
    IsPasanganMergeBawah = (ma.Rows.count = 2 And ma.Row = rowBawah - 1)
End Function
Private Function BulanBlokBawah(ByVal sws As Worksheet, ByVal r As Long) As String
    Dim i As Long, t As String
    For i = r + 1 To r + 40
        If i > r + 1 Then
            If Len(Trim$(SafeNilai(sws, i, 1))) > 0 Then Exit For
        End If
        t = UCase$(Trim$(SafeNilai(sws, i, 15)))
        If Len(t) > 0 Then
            BulanBlokBawah = t
            Exit Function
        End If
    Next i
End Function
' Bulan untuk baris dropdown. Baris Upah Pekerja (s+31) mengambil bulan dari header set (O di s).
Private Function BulanBarisDropdown(ByVal sws As Worksheet, ByVal r As Long) As String
    Dim b As String, s As Long

    b = UCase$(Trim$(SafeNilai(sws, r, 15)))
    If Len(b) = 0 Then
        If r >= 527 And r <= 876 Then s = 527 + 35 * ((r - 527) \ 35)
        If r >= 878 And r <= 1227 Then s = 878 + 35 * ((r - 878) \ 35)
        If s > 0 Then
            If r - s = 31 Then b = UCase$(Trim$(SafeNilai(sws, s, 15)))
        End If
    End If
    BulanBarisDropdown = b
End Function
Private Function BulanDariTeks(ByVal kn As String) As String
    Dim p As Long, w As String
    p = InStr(1, kn, "BULAN ")
    If p = 0 Then Exit Function
    w = Trim$(Mid$(kn, p + 6))
    If InStr(1, "|JANUARI|FEBRUARI|MARET|APRIL|MEI|JUNI|JULI|AGUSTUS|SEPTEMBER|OKTOBER|NOVEMBER|DESEMBER|", "|" & w & "|") > 0 Then
        BulanDariTeks = "TUNAI " & w
    End If
End Function
Public Sub SiapkanListUraianSemua()
    Dim nama As Variant, ws As Worksheet, laporan As String

    For Each nama In Array("U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
                           "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        On Error GoTo 0
        If ws Is Nothing Then
            laporan = laporan & nama & ": sheet tidak ada" & vbCrLf
        Else
            laporan = laporan & SiapkanUraianSatuSheet(ws) & vbCrLf
        End If
    Next nama

    MsgBox laporan, vbInformation, "SiapkanListUraianSemua"
End Sub

Private Function NormKey(ByVal s As String) As String
    Dim t As String
    t = Replace(s, Chr(160), " ")
    t = UCase$(Trim$(t))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormKey = t
End Function
Public Sub DiagKandidat_UFeb()
    Dim wsU As Worksheet, usedDict As Object
    Dim nama As Variant, sws As Worksheet
    Dim r As Long, k As String, kn As String, af As String, rowO As String, curMo As String
    Dim laporan As String, status As String

    Set wsU = ThisWorkbook.Worksheets("U-feb")
    Set usedDict = CreateObject("Scripting.Dictionary")
    For r = 3 To 52
        kn = NormKey(CStr(wsU.Cells(r, 6).text))
        If Len(kn) > 0 Then usedDict(kn) = r
    Next r

    For Each nama In Array("TAHAP I", "TAHAP II")
        Set sws = ThisWorkbook.Worksheets(CStr(nama))
        curMo = ""
        For r = 12 To 1254
            af = SafeRumus(sws, r, 1)
            rowO = UCase$(Trim$(SafeNilai(sws, r, 15)))
            If InStr(1, af, "menu8!", vbTextCompare) > 0 Or InStr(1, SafeRumus(sws, r, 4), "menu8!", vbTextCompare) > 0 Then curMo = rowO
            k = Trim$(SafeNilai(sws, r, 3))
            If Len(k) = 0 And Left$(af, 2) = "=""" Then k = Trim$(SafeNilai(sws, r, 1))
            kn = NormKey(k)
            If Len(kn) > 0 And (InStr(kn, "PAGAR") > 0 Or InStr(kn, "TOLIET") > 0) Then
                If Len(rowO) = 0 Then rowO = curMo
                If usedDict.Exists(kn) Then
                    status = "SUDAH DIPILIH di F" & usedDict(kn)
                Else
                    status = "tersedia"
                End If
                laporan = laporan & nama & " baris " & r & " | O=" & rowO & " | " & Left$(kn, 45) & " | " & status & vbCrLf
            End If
        Next r
    Next nama

    If Len(laporan) = 0 Then laporan = "Tidak ada kandidat Pagar/Toliet."
    MsgBox laporan, vbInformation, "DiagKandidat_UFeb"
End Sub
' Perbarui daftar hanya untuk sheet U yang bulannya sama dengan bulanTeks, misalnya "TUNAI FEBRUARI"
Public Sub RefreshUSheetBulan(ByVal bulanTeks As String)
    Dim nama As Variant, ws As Worksheet
    For Each nama In Array("U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
                           "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
        If BulanDariNamaSheet(CStr(nama)) = bulanTeks Then
            Set ws = Nothing
            On Error Resume Next
            Set ws = ThisWorkbook.Worksheets(CStr(nama))
            On Error GoTo 0
            If Not ws Is Nothing Then SiapkanUraianSatuSheet ws
        End If
    Next nama
End Sub

' Perbarui semua sheet U (dipakai saat judul atau nominal berubah)
Public Sub RefreshSemuaU()
    Dim nama As Variant, ws As Worksheet
    For Each nama In Array("U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
                           "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        On Error GoTo 0
        If Not ws Is Nothing Then SiapkanUraianSatuSheet ws
    Next nama
End Sub

Public Sub DiagAlasan_Feb()
    Dim sws As Worksheet, r As Long, af As String, df As String
    Dim rowO As String, cur As String, mo As String, k As String
    Dim nomS As String, laporan As String, alasan As String

    Set sws = ThisWorkbook.Worksheets("TAHAP I")
    cur = ""

    For r = 878 To 960
        af = SafeRumus(sws, r, 1)
        df = SafeRumus(sws, r, 4)
        rowO = UCase$(Trim$(SafeNilai(sws, r, 15)))

        If InStr(1, af, "menu8!", vbTextCompare) > 0 Or InStr(1, df, "menu8!", vbTextCompare) > 0 Then
            cur = rowO
            laporan = laporan & r & " [HEADER] O=" & rowO & vbCrLf
        ElseIf Left$(af, 2) = "=""" Then
            mo = rowO: If Len(mo) = 0 Then mo = cur
            nomS = SafeNilai(sws, r, 12)
            k = Trim$(SafeNilai(sws, r, 1))
            If mo <> "TUNAI FEBRUARI" Then
                alasan = "bulan bukan FEBRUARI (" & mo & ")"
            ElseIf Not IsNumeric(nomS) Then
                alasan = "L bukan angka [" & nomS & "]"
            ElseIf val(nomS) <= 0 Then
                alasan = "L = 0"
            Else
                alasan = "LOLOS"
            End If
            laporan = laporan & r & " [JUDUL] " & Left$(k, 35) & " | O=" & rowO & " | " & alasan & vbCrLf
        End If
    Next r

    MsgBox laporan, vbInformation, "DiagAlasan_Feb"
End Sub
Public Sub RefreshDariPerubahanO(ByVal sh As Worksheet, ByVal c As Range)
    Dim bulanBaru As String, bulanLama As String, kunci As String

    bulanBaru = UCase$(Trim$(CStr(c.Value)))
    kunci = sh.Name & "!" & c.Address(False, False)

    bulanLama = ""
    If Not gNilaiLama Is Nothing Then
        If gNilaiLama.Exists(kunci) Then bulanLama = UCase$(Trim$(CStr(gNilaiLama(kunci))))
    End If

    ' Perbarui sheet U bulan baru dan bulan lama (uraian pindah dari bulan lama)
    If Len(bulanBaru) > 0 Then RefreshUSheetBulan bulanBaru
    If Len(bulanLama) > 0 And bulanLama <> bulanBaru Then RefreshUSheetBulan bulanLama

    ' Catat nilai baru sebagai "nilai lama" untuk perubahan berikutnya
    If gNilaiLama Is Nothing Then Set gNilaiLama = CreateObject("Scripting.Dictionary")
    gNilaiLama(kunci) = bulanBaru
End Sub
' Kosongkan kolom O atau P di seluruh baris blok (baris h+1 sampai sebelum header berikutnya)
Private Sub KosongkanBlok(ByVal sh As Worksheet, ByVal h As Long, ByVal kolom As Long)
    Dim nxt As Long, r As Long

    nxt = NextHeader(sh, h)
    For r = h + 1 To nxt - 1
        If Len(CStr(sh.Cells(r, kolom).Value)) > 0 Then
            sh.Cells(r, kolom).ClearContents
        End If
    Next r
End Sub
Public Sub PerbaikiGateJudul()
    Dim namaSheet As Variant, sh As Worksheet
    Dim r As Long, i As Long, h As Long, jumlah As Long
    Dim wasProt As Boolean
    Dim arr As Variant, f As String
    Dim aVal As String, cVal As String

    MulaiCepat
    On Error GoTo ErrHandler

    For Each namaSheet In Array("TAHAP I", "TAHAP II")
        Set sh = ThisWorkbook.Worksheets(CStr(namaSheet))

        wasProt = sh.ProtectContents
        If wasProt Then
            If Not BukaSheetAman(sh) Then GoTo LanjutSheet
        End If

        For r = BARIS_MULAI To 1226
            If Not IsHeaderRow(sh, r) Then
                aVal = Trim$(CStr(sh.Cells(r, 1).Value))
                cVal = Trim$(CStr(sh.Cells(r, 3).Value))

                ' Hanya baris judul: A berisi teks, C kosong
                If Len(aVal) > 0 And Not IsNumeric(aVal) And Len(cVal) = 0 Then
                    h = HeaderUntuk(sh, r)
                    If h > 0 Then
                        arr = sh.Range(sh.Cells(r, 1), sh.Cells(r, 120)).Formula
                        For i = 1 To 120
                            f = CStr(arr(1, i))
                            If InStr(1, f, "IF(O" & r & "=", vbBinaryCompare) > 0 Then
                                sh.Cells(r, i).Formula = Replace(f, "IF(O" & r & "=", "IF(O" & h & "=")
                                jumlah = jumlah + 1
                            End If
                        Next i
                    End If
                End If
            End If
        Next r

        If wasProt Then KunciSheetAman sh
LanjutSheet:
    Next namaSheet

selesai:
    SelesaiCepat
    MsgBox jumlah & " rumus judul diarahkan ke bulan header.", vbInformation, "PerbaikiGateJudul"
    Exit Sub

ErrHandler:
    MsgBox "Gagal: " & Err.Description & " (error " & Err.Number & ")", vbCritical, "PerbaikiGateJudul"
    Resume selesai
End Sub
Public Sub PasangSemuaDropdownTukang()
    RefreshListTarif
    PasangDropdownTukang ThisWorkbook.Worksheets("TAHAP I")
    PasangDropdownTukang ThisWorkbook.Worksheets("TAHAP II")
    MsgBox "Dropdown tukang dan kuli sudah dipasang.", vbInformation, "PasangSemuaDropdownTukang"
End Sub

' Menyusun daftar tarif dari dbtukang-t1 dan dbtukang-t2
Public Sub RefreshListTarif()
    RefreshDbTarif "dbtukang-t1", "T1"
    RefreshDbTarif "dbtukang-t2", "T2"
End Sub

Private Sub RefreshDbTarif(ByVal namaDb As String, ByVal suf As String)
    Dim ws As Worksheet, r As Long, cT As Long, cK As Long
    Dim jab As String, tar As Variant, wasProt As Boolean

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(namaDb)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub

    wasProt = ws.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(ws) Then Exit Sub
    End If

    ws.Range("M3:N200").ClearContents
    cT = 3: cK = 3
    For r = 3 To 200
        jab = UCase$(Trim$(CStr(ws.Cells(r, 5).Value)))
        tar = ws.Cells(r, 6).Value
        If Not IsEmpty(tar) Then
            If IsNumeric(tar) Then
                If jab = "TUKANG" And cT <= 200 Then
                    ws.Cells(cT, 13).Value = CDbl(tar): cT = cT + 1
                ElseIf jab = "KULI" And cK <= 200 Then
                    ws.Cells(cK, 14).Value = CDbl(tar): cK = cK + 1
                End If
            End If
        End If
    Next r

    If wasProt Then KunciSheetAman ws

    On Error Resume Next
    ThisWorkbook.Names("TarifTukang_" & suf).Delete
    ThisWorkbook.Names("TarifKuli_" & suf).Delete
    On Error GoTo 0

    ThisWorkbook.Names.Add Name:="TarifTukang_" & suf, _
        RefersTo:="=OFFSET('" & namaDb & "'!$M$3,0,0,MAX(1,COUNT('" & namaDb & "'!$M$3:$M$200)),1)"
    ThisWorkbook.Names.Add Name:="TarifKuli_" & suf, _
        RefersTo:="=OFFSET('" & namaDb & "'!$N$3,0,0,MAX(1,COUNT('" & namaDb & "'!$N$3:$N$200)),1)"
End Sub

' Pasang atau hapus dropdown L untuk SATU baris upah tukang/kuli
Public Sub PasangDropdownRow(ByVal sh As Worksheet, ByVal r As Long)
    Dim suf As String, d As String, jenisNama As String
    Dim vE As Variant, vH As Variant, qty As Double, wasProt As Boolean

    If r < 527 Or r > 1226 Then Exit Sub
    If sh.Name = "TAHAP I" Then
        suf = "T1"
    ElseIf sh.Name = "TAHAP II" Then
        suf = "T2"
    Else
        Exit Sub
    End If

    ' Hanya baris upah (D diawali "Upah ")
    d = UCase$(Trim$(CStr(sh.Cells(r, 4).Value)))
    If Left$(d, 5) <> "UPAH " Then Exit Sub
    If InStr(1, d, "TUKANG", vbBinaryCompare) > 0 Then
        jenisNama = "TarifTukang_"
    ElseIf InStr(1, d, "KULI", vbBinaryCompare) > 0 Then
        jenisNama = "TarifKuli_"
    Else
        Exit Sub
    End If

    ' Jumlah = E x H (sama dengan rumus J), dihitung langsung
    qty = 0
    vE = sh.Cells(r, 5).Value
    vH = sh.Cells(r, 8).Value
    If Not IsEmpty(vE) And Not IsEmpty(vH) Then
        If IsNumeric(vE) And IsNumeric(vH) Then qty = CDbl(vE) * CDbl(vH)
    End If

    wasProt = sh.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(sh) Then Exit Sub
    End If

    On Error Resume Next
    sh.Cells(r, 12).Validation.Delete
    On Error GoTo 0

    If qty <> 0 Then
        sh.Cells(r, 12).Validation.Add Type:=xlValidateList, _
            AlertStyle:=xlValidAlertStop, Formula1:="=" & jenisNama & suf
    End If

    If wasProt Then KunciSheetAman sh
End Sub

' Pasang dropdown untuk seluruh baris 527-1226 (dipakai sekali sebagai awal)
Public Sub PasangDropdownTukang(ByVal sh As Worksheet)
    Dim r As Long
    For r = 527 To 1226
        PasangDropdownRow sh, r
    Next r
End Sub

Public Sub AturCetakSatuLembar(ByVal ws As Worksheet)
    Dim wasProt As Boolean, r As Long, lastR As Long, vis As Long

    wasProt = ws.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(ws) Then Exit Sub
    End If

    ' Hapus page break manual
    ws.ResetAllPageBreaks

    ' Baris terakhir yang berisi data (kolom A sampai P)
    lastR = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, _
                          SearchDirection:=xlPrevious).Row

    ' Hitung baris yang tidak disembunyikan filter
    For r = 1 To lastR
        If Not ws.Rows(r).Hidden Then vis = vis + 1
    Next r

    With ws.PageSetup
        .PrintArea = "$A$1:$P$" & lastR
        .Zoom = False
        .FitToPagesWide = 1
        If vis <= BATAS_1_LEMBAR Then
            .FitToPagesTall = 1          ' muat 1 lembar
        Else
            .FitToPagesTall = False      ' boleh lebih dari 1 lembar, tapi lebar tetap 1 halaman
        End If
    End With

    If wasProt Then KunciSheetAman ws
End Sub
' Daftar nama tukang untuk dropdown (dari kolom D dbtukang-tx, sesuai tahap)
Public Sub SiapkanNamaTukangSemua()
    Dim suf As Variant, db As String
    For Each suf In Array("T1", "T2")
        db = "dbtukang-t" & Mid$(CStr(suf), 2, 1)
        On Error Resume Next
        ThisWorkbook.Names("NamaTukang_" & suf).Delete
        On Error GoTo 0
        ThisWorkbook.Names.Add Name:="NamaTukang_" & suf, _
            RefersTo:="=OFFSET('" & db & "'!$D$3,0,0,MAX(1,COUNTA('" & db & "'!$D$3:$D$200)),1)"
    Next suf
End Sub

Public Sub PasangDropdownUpahU(ByVal ws As Worksheet)
    Dim r As Long, c As Variant, t As String, suf As String, db As String
    Dim nmCell As Range, nomCell As Range, addr As String, wasProt As Boolean
    Dim isPek As Boolean, dvF As String, nf As String

    If BulanDariNamaSheet(ws.Name) = "" Then Exit Sub
    suf = "T" & CStr(TahapKe(ws))
    db = "dbtukang-t" & CStr(TahapKe(ws))

    wasProt = ws.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(ws) Then Exit Sub
    End If

    For r = 3 To 52
        t = LCase$(CStr(ws.Cells(r, 6).text))
        isPek = (InStr(1, t, "upah pekerja", vbTextCompare) > 0)

        For Each c In Array(10, 14, 18, 22, 26, 30, 34, 38, 42, 46)
            Set nmCell = ws.Cells(r, c)
            Set nomCell = ws.Cells(r, c + 2)
            addr = nmCell.Address(False, False)

            If isPek Then
                ' Baris upah pekerja: dropdown nama + nominal dari dbtukang
                On Error Resume Next
                nmCell.Validation.Delete
                On Error GoTo 0
                nmCell.Validation.Add Type:=xlValidateList, _
                    AlertStyle:=xlValidAlertWarning, Formula1:="=NamaTukang_" & suf

                If Not nomCell.HasFormula Then
                    nomCell.Formula = "=IF(" & addr & "="""","""",IFERROR(INDEX('" & db & "'!$F$3:$F$200," & _
                        "MATCH(" & addr & ",'" & db & "'!$D$3:$D$200,0)),""""))"
                End If
            Else
                ' Bukan upah pekerja: hapus dropdown tukang dan rumus nominal tukang,
                ' lalu nominal kembali bisa diisi manual

                dvF = ""
                On Error Resume Next
                dvF = nmCell.Validation.Formula1
                On Error GoTo 0
                If InStr(1, dvF, "NamaTukang_", vbTextCompare) > 0 Then
                    On Error Resume Next
                    nmCell.Validation.Delete
                    On Error GoTo 0
                End If

                nf = ""
                If nomCell.HasFormula Then nf = nomCell.Formula
                If InStr(1, nf, "dbtukang-t", vbTextCompare) > 0 And _
                   InStr(1, nf, "MATCH(", vbTextCompare) > 0 Then
                    nomCell.ClearContents
                End If
            End If
        Next c
    Next r

    If wasProt Then KunciSheetAman ws
End Sub
Public Sub SiapkanSemuaUpahPekerja()
    Dim nama As Variant, ws As Worksheet
    Dim r As Long, n As Long, laporan As String, errMsg As String
    Dim adaNama As Boolean

    ' 1. Buat daftar nama tukang (NamaTukang_T1 dan T2)
    On Error Resume Next
    SiapkanNamaTukangSemua
    If Err.Number <> 0 Then errMsg = errMsg & "Nama tukang: " & Err.Description & vbCrLf: Err.Clear
    On Error GoTo 0

    adaNama = False
    On Error Resume Next
    adaNama = Not ThisWorkbook.Names("NamaTukang_T1") Is Nothing
    On Error GoTo 0
    laporan = "Named range NamaTukang_T1 ada: " & adaNama & vbCrLf & vbCrLf

    ' 2. Pasang dropdown dan nominal di setiap sheet U
    For Each nama In Array("U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
                           "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        On Error GoTo 0

        If ws Is Nothing Then
            laporan = laporan & nama & ": sheet tidak ada" & vbCrLf
        Else
            n = 0
            For r = 3 To 52
                If InStr(1, LCase$(CStr(ws.Cells(r, 6).text)), "upah pekerja", vbTextCompare) > 0 Then n = n + 1
            Next r

            On Error Resume Next
            PasangDropdownUpahU ws
            If Err.Number <> 0 Then errMsg = errMsg & nama & ": " & Err.Description & vbCrLf: Err.Clear
            On Error GoTo 0

            laporan = laporan & nama & ": " & n & " baris upah pekerja" & vbCrLf
        End If
    Next nama

    If Len(errMsg) > 0 Then laporan = laporan & vbCrLf & "ERROR:" & vbCrLf & errMsg
    MsgBox laporan, vbInformation, "SiapkanSemuaUpahPekerja"
End Sub

Private Function BulanDariLabel(ByVal teks As String) As String
    Dim p As Long, nama As String
    p = InStr(1, teks, " Bulan ", vbTextCompare)
    If p = 0 Then Exit Function
    nama = UCase$(Trim$(Mid$(teks, p + 7)))
    If nama = "" Then Exit Function
    BulanDariLabel = "TUNAI " & nama
End Function
Public Sub JadwalkanRefreshUraian(ByVal namaSheet As String)
    ' Batalkan jadwal sebelumnya agar tidak menumpuk
    On Error Resume Next
    If Len(gNamaRefresh) > 0 Then
        Application.OnTime EarliestTime:=gJadwalRefresh, Procedure:="RefreshUraianAktif", Schedule:=False
    End If
    Err.Clear
    On Error GoTo 0

    gNamaRefresh = namaSheet
    gJadwalRefresh = Now + TimeSerial(0, 0, 1)

    On Error Resume Next
    Application.OnTime EarliestTime:=gJadwalRefresh, Procedure:="RefreshUraianAktif"
    On Error GoTo 0
End Sub

' Dipanggil dari Workbook_BeforeClose agar tidak ada jadwal tertinggal
Public Sub BatalkanRefreshUraian()
    On Error Resume Next
    If Len(gNamaRefresh) > 0 Then
        Application.OnTime EarliestTime:=gJadwalRefresh, Procedure:="RefreshUraianAktif", Schedule:=False
    End If
    On Error GoTo 0
    gNamaRefresh = ""
End Sub

Public Sub RefreshUraianAktif()
    Dim ws As Worksheet
    Dim hasil As String
    If gSedangUpdate Then Exit Sub
    If Len(gNamaRefresh) = 0 Then Exit Sub

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(gNamaRefresh)
    On Error GoTo 0
    gNamaRefresh = ""

    If ws Is Nothing Then Exit Sub
    If BulanDariNamaSheet(ws.Name) = "" Then Exit Sub

    If ActiveSheet Is Nothing Then Exit Sub
    If StrComp(ActiveSheet.Name, ws.Name, vbTextCompare) <> 0 Then Exit Sub

    hasil = SiapkanUraianSatuSheet(ws)
End Sub
Public Sub PasangUraianTanpaB()
    Dim cfg As Variant, k As Long, ws As Worksheet
    Dim sh As String, col As String, bulan As String

    cfg = Array( _
        Array("TAHAP I", "Y", "TUNAI JANUARI"), _
        Array("TAHAP I", "AA", "TUNAI FEBRUARI"), _
        Array("TAHAP I", "AC", "TUNAI MARET"), _
        Array("TAHAP I", "AE", "TUNAI APRIL"), _
        Array("TAHAP I", "AG", "TUNAI MEI"), _
        Array("TAHAP I", "AI", "TUNAI JUNI"), _
        Array("TAHAP II", "Y", "TUNAI JULI"), _
        Array("TAHAP II", "AA", "TUNAI AGUSTUS"), _
        Array("TAHAP II", "AC", "TUNAI SEPTEMBER"), _
        Array("TAHAP II", "AE", "TUNAI OKTOBER"), _
        Array("TAHAP II", "AG", "TUNAI NOVEMBER"), _
        Array("TAHAP II", "AI", "TUNAI DESEMBER"))

    For k = 0 To UBound(cfg)
        sh = cfg(k)(0): col = cfg(k)(1): bulan = cfg(k)(2)
        Set ws = ThisWorkbook.Worksheets(sh)
        If BukaSheetAman(ws) Then
            ws.Range(col & "12:" & col & "1254").Formula = _
                "=IF($CD12=""" & bulan & """,IF(C12<>"""",C12,IF(A12<>"""",A12,"""")),"""")"
            KunciSheetAman ws
        End If
    Next k
    MsgBox "Rumus uraian (tanpa kolom B) sudah dipasang.", vbInformation
End Sub
' Mengisi rumus BX3:BX52 di sheet U-xxx HANYA pada sel yang kosong (tanpa rumus).
' Rumus sama persis dengan pola BX12 di U-feb, hanya teks bulan yang menyesuaikan sheet.
' Mengisi rumus BX3:BX52 di sheet U-xxx HANYA pada sel yang kosong (tanpa rumus).
' Rumus sama dengan pola BX12 di U-feb; hanya teks bulan yang menyesuaikan nama sheet.
Public Sub PulihkanRumusBXU()
    Dim nm As Variant, ws As Worksheet, r As Long
    Dim bulanTeks As String, wasProt As Boolean, jumlah As Long, total As Long
    Dim ringkasan As String

    Application.EnableEvents = False
    For Each nm In Array("U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
                         "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        bulanTeks = NamaBulanBXU(ws.Name)
        If Len(bulanTeks) = 0 Then GoTo Lanjut

        wasProt = ws.ProtectContents
        If wasProt Then
            If Not BukaSheetAman(ws) Then
                MsgBox "Proteksi " & ws.Name & " tidak bisa dibuka. Dilewati.", vbExclamation
                GoTo Lanjut
            End If
        End If

        jumlah = 0
        For r = 3 To 52
            If Not ws.Cells(r, 76).HasFormula Then
                If Len(CStr(ws.Cells(r, 76).Value)) = 0 Then
                    ws.Cells(r, 76).Formula = BuatRumusBXU(r, bulanTeks)
                    jumlah = jumlah + 1
                End If
            End If
        Next r

        If wasProt Then KunciSheetAman ws
        ringkasan = ringkasan & ws.Name & ": " & jumlah & " sel diisi" & vbCrLf
        total = total + jumlah
Lanjut:
    Next nm
    Application.EnableEvents = True

    MsgBox "Selesai. Total sel BX yang diisi: " & total & vbCrLf & vbCrLf & ringkasan, vbInformation
End Sub

' Nama bulan untuk teks BX, dari nama sheet U-xxx
Private Function NamaBulanBXU(ByVal namaSheet As String) As String
    Select Case LCase$(Mid$(namaSheet, 3))
        Case "jan": NamaBulanBXU = "Januari"
        Case "feb": NamaBulanBXU = "Februari"
        Case "mar": NamaBulanBXU = "Maret"
        Case "apr": NamaBulanBXU = "April"
        Case "mei": NamaBulanBXU = "Mei"
        Case "jun": NamaBulanBXU = "Juni"
        Case "jul": NamaBulanBXU = "Juli"
        Case "ags": NamaBulanBXU = "Agustus"
        Case "sep": NamaBulanBXU = "September"
        Case "okt": NamaBulanBXU = "Oktober"
        Case "nov": NamaBulanBXU = "November"
        Case "des": NamaBulanBXU = "Desember"
        Case Else:  NamaBulanBXU = ""
    End Select
End Function

' Rumus BX untuk baris r, sama dengan pola BX12 di U-feb
Private Function BuatRumusBXU(ByVal r As Long, ByVal bulanTeks As String) As String
    Dim daftarU As Variant, u As Variant, hitung As String, q As String

    q = Chr$(34)
    daftarU = Array("jan", "feb", "mar", "apr", "mei", "jun", "jul", "ags", "sep", "okt", "nov", "des")
    For Each u In daftarU
        If Len(hitung) > 0 Then hitung = hitung & "+"
        hitung = hitung & "COUNTIF('U-" & u & "'!$F$3:$F$52,F" & r & ")"
    Next u

    BuatRumusBXU = "=IF(F" & r & "=" & q & q & "," & q & q & ",IF(" & hitung & ">COUNTIF($F$3:$F$52,F" & r & _
                   ")," & "F" & r & "&" & q & " Bulan " & bulanTeks & q & ",F" & r & "))"
End Function

' Rumus BX untuk baris r, sama dengan pola di BX12 (U-feb)
Private Function BuatRumusBX(ByVal r As Long, ByVal bulanTeks As String) As String
    Dim daftarU As Variant, u As Variant, hitung As String, q As String

    q = Chr$(34)
    daftarU = Array("jan", "feb", "mar", "apr", "mei", "jun", "jul", "ags", "sep", "okt", "nov", "des")
    For Each u In daftarU
        If Len(hitung) > 0 Then hitung = hitung & "+"
        hitung = hitung & "COUNTIF('U-" & u & "'!$F$3:$F$52,F" & r & ")"
    Next u

    BuatRumusBX = "=IF(F" & r & "=" & q & q & "," & q & q & ",IF(" & hitung & ">COUNTIF($F$3:$F$52,F" & r & _
                  ")," & "F" & r & "&" & q & " Bulan " & bulanTeks & q & ",F" & r & "))"
End Function
Public Sub CatatLogin(ByVal pesan As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open Environ("TEMP") & "\bos_debug_login.txt" For Append As #f
    Print #f, Format(Now, "hh:nn:ss") & "  " & pesan
    Close #f
    On Error GoTo 0
End Sub
'==========================================================================
' TOMBOL ALL / UP / CLEAR SHEET TAHAP (blok 217 s.d. 1254, termasuk baris 877)
'==========================================================================
' Pola:
'   E = baris startRow+1 s.d. endRow        (blok 217-496 dan 1229)
'   H = baris startRow+2 s.d. endRow-4 dan endRow-2 s.d. endRow-1
'       (detail + Upah Tukang/Kuli; header upah dan total dilewati)
' Baris 877 (judul pelengkap blok 878) ikut blok 878:
'   tampil hanya jika blok 878-1227 punya judul aktif di bulan filter O10.
' Kolom AQ = "X" berarti baris dikunci level 1 (ALL tidak membuka).
' Rumus (J, M, dll) TIDAK PERNAH dihapus oleh CLEAR.
'==========================================================================

Private Function IsBarisDalamBlokTahap(ByVal r As Long, ByVal pola As String, _
                                       ByVal startRow As Long, ByVal endRow As Long) As Boolean
    If pola = "E" Then
        IsBarisDalamBlokTahap = (r >= startRow + 1 And r <= endRow)
    Else
        IsBarisDalamBlokTahap = ((r >= startRow + 2 And r <= endRow - 4) Or _
                                 (r >= endRow - 2 And r <= endRow - 1))
    End If
End Function

' True kalau baris punya isi (judul, detail, atau nilai)
Private Function BarisAdaIsiTahap(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim v As Variant
    If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then BarisAdaIsiTahap = True: Exit Function
    If Len(Trim$(CStr(ws.Cells(r, 3).Value))) > 0 Then BarisAdaIsiTahap = True: Exit Function
    If Len(Trim$(CStr(ws.Cells(r, 4).Value))) > 0 Then BarisAdaIsiTahap = True: Exit Function
    v = ws.Cells(r, 12).Value                       ' L (tarif / jumlah)
    If Not IsEmpty(v) Then
        If IsNumeric(v) Then
            If CDbl(v) <> 0 Then BarisAdaIsiTahap = True: Exit Function
        End If
    End If
    BarisAdaIsiTahap = False
End Function

' Nilai angka sel (teks/kosong = 0). Nama unik agar tidak bentrok.
Private Function AngkaSelTahap(ByVal ws As Worksheet, ByVal r As Long, ByVal kol As Long) As Double
    Dim v As Variant
    v = ws.Cells(r, kol).Value
    If Not IsEmpty(v) And IsNumeric(v) Then AngkaSelTahap = CDbl(v) Else AngkaSelTahap = 0
End Function

' Baris 877 tampil? (sama dengan logika filter: blok 878-1227 aktif di bulan O10)
Public Function TampilBaris877Tahap(ByVal ws As Worksheet, ByVal bulan As String) As Boolean
    Dim m8 As Worksheet, adaKonfig As Boolean, s As Long, aktif As Boolean

    Set m8 = ThisWorkbook.Worksheets("menu8")
    If UCase$(ws.Name) = "TAHAP I" Then
        adaKonfig = Application.WorksheetFunction.CountA(m8.Range("K7:K16")) > 0
    Else
        adaKonfig = Application.WorksheetFunction.CountA(m8.Range("K19:K28")) > 0
    End If
    If Not adaKonfig Then Exit Function

    For s = 878 To 1193 Step 35
        aktif = (AngkaSelTahap(ws, s + 1, 12) <> 0) Or _
                (AngkaSelTahap(ws, s + 32, 10) <> 0) Or _
                (AngkaSelTahap(ws, s + 33, 10) <> 0)
        If aktif Then
            If bulan = "" Or bulan = "VIEW ALL" Then
                TampilBaris877Tahap = True
                Exit Function
            ElseIf InStr(UCase$(Trim$(CStr(ws.Cells(s, 15).Text))), bulan) > 0 Then
                TampilBaris877Tahap = True
                Exit Function
            End If
        End If
    Next s
End Function

Private Sub AturExcelTahapCepat(ByVal aktif As Boolean)
    On Error Resume Next
    If aktif Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
    On Error GoTo 0
End Sub

' ---------- aksi per blok ----------
Private Sub UpBlokTahap(ByVal ws As Worksheet, ByVal pola As String, _
                        ByVal startRow As Long, ByVal endRow As Long)
    Dim r As Long
    For r = startRow To endRow
        If IsBarisDalamBlokTahap(r, pola, startRow, endRow) Then
            ws.Rows(r).Hidden = Not BarisAdaIsiTahap(ws, r)
        End If
    Next r
End Sub

Private Sub AllBlokTahap(ByVal ws As Worksheet, ByVal pola As String, _
                         ByVal startRow As Long, ByVal endRow As Long)
    Dim r As Long
    For r = startRow To endRow
        If IsBarisDalamBlokTahap(r, pola, startRow, endRow) Then
            If CStr(ws.Range("AQ" & r).Value) <> "X" Then
                ws.Range("AR" & r).ClearContents
                ws.Range("AS" & r).ClearContents
                ws.Rows(r).Hidden = False
            End If
        End If
    Next r
End Sub

Private Sub ClearBlokTahap(ByVal ws As Worksheet, ByVal pola As String, _
                           ByVal startRow As Long, ByVal endRow As Long)
    Dim r As Long, kol As Variant, c As Range, k As Long
    ' Kolom input yang dikosongkan. Kolom rumus (J, M) dan label bulan (O) TIDAK disentuh.
    kol = Array("D", "E", "H", "L")
    For r = startRow To endRow
        If IsBarisDalamBlokTahap(r, pola, startRow, endRow) Then
            If CStr(ws.Range("AQ" & r).Value) <> "X" Then
                For k = LBound(kol) To UBound(kol)
                    Set c = ws.Range(kol(k) & r)
                    If Not c.HasFormula Then c.ClearContents
                Next k
            End If
        End If
    Next r
End Sub

' Baris 877 hanya untuk blok 878 (ikut logika filter bulan)
Private Sub Tangani877Tahap(ByVal ws As Worksheet, ByVal aksi As String)
    Dim bulan As String, tampil As Boolean
    bulan = UCase$(Trim$(CStr(ws.Range("O10").Text)))
    If bulan = "VIEW ALL" Then bulan = ""
    tampil = TampilBaris877Tahap(ws, bulan)

    Select Case aksi
        Case "UP"
            ws.Rows(877).Hidden = Not tampil
        Case "ALL"
            If CStr(ws.Range("AQ877").Value) <> "X" Then
                ws.Range("AR877").ClearContents
                ws.Range("AS877").ClearContents
                ws.Rows(877).Hidden = Not tampil
                If Not tampil Then ws.Range("AS877").Value = "X"
            End If
        Case "CLEAR"
            ' baris 877 tidak punya input, tidak diubah
    End Select
End Sub

' Dipanggil dari semua tombol blok (lihat wrapper di bawah)
Public Sub JalankanBlokTahap(ByVal aksi As String, ByVal startRow As Long, _
                             ByVal pola As String, ByVal endRow As Long)
    Dim ws As Worksheet, wasProt As Boolean, jawab As VbMsgBoxResult

    Set ws = ActiveSheet
    If Not IsSheetTahap(ws) Then
        MsgBox "Tombol ini hanya untuk sheet TAHAP I atau TAHAP II.", vbExclamation, "Tombol " & aksi
        Exit Sub
    End If

    If aksi = "CLEAR" Then
        jawab = MsgBox("Kosongkan isi blok " & startRow & " s.d. " & endRow & " di " & ws.Name & "?" & vbCrLf & _
                       "Rumus tidak ikut dihapus.", vbYesNo + vbExclamation, "Konfirmasi CLEAR")
        If jawab <> vbYes Then Exit Sub
        jawab = MsgBox("Yakin? Data input di blok ini akan dikosongkan.", vbYesNo + vbCritical, "Konfirmasi ke-2")
        If jawab <> vbYes Then Exit Sub
    End If

    On Error GoTo ErrHandler
    wasProt = ws.ProtectContents
    If wasProt Then
        If Not BukaSheetAman(ws) Then
            MsgBox "Proteksi " & ws.Name & " tidak bisa dibuka.", vbExclamation
            Exit Sub
        End If
    End If

    AturExcelTahapCepat True
    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    Select Case aksi
        Case "UP":    UpBlokTahap ws, pola, startRow, endRow
        Case "ALL":   AllBlokTahap ws, pola, startRow, endRow
        Case "CLEAR": ClearBlokTahap ws, pola, startRow, endRow
    End Select

    If startRow = 878 Then Tangani877Tahap ws, aksi

Selesai:
    AturExcelTahapCepat False
    If wasProt Then KunciSheetAman ws
    Exit Sub

ErrHandler:
    MsgBox "GAGAL menjalankan " & aksi & "." & vbCrLf & _
           "Sheet: " & ws.Name & ", blok " & startRow & "-" & endRow & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical, "Tombol " & aksi
    Resume Selesai
End Sub

' ---------- tombol (dipanggil dari shape di sheet TAHAP) ----------
Public Sub tombolup217(): JalankanBlokTahap "UP", 217, "E", 247: End Sub
Public Sub tombolall217(): JalankanBlokTahap "ALL", 217, "E", 247: End Sub
Public Sub tombolclear217(): JalankanBlokTahap "CLEAR", 217, "E", 247: End Sub
Public Sub tombolup248(): JalankanBlokTahap "UP", 248, "E", 278: End Sub
Public Sub tombolall248(): JalankanBlokTahap "ALL", 248, "E", 278: End Sub
Public Sub tombolclear248(): JalankanBlokTahap "CLEAR", 248, "E", 278: End Sub
Public Sub tombolup279(): JalankanBlokTahap "UP", 279, "E", 309: End Sub
Public Sub tombolall279(): JalankanBlokTahap "ALL", 279, "E", 309: End Sub
Public Sub tombolclear279(): JalankanBlokTahap "CLEAR", 279, "E", 309: End Sub
Public Sub tombolup310(): JalankanBlokTahap "UP", 310, "E", 340: End Sub
Public Sub tombolall310(): JalankanBlokTahap "ALL", 310, "E", 340: End Sub
Public Sub tombolclear310(): JalankanBlokTahap "CLEAR", 310, "E", 340: End Sub
Public Sub tombolup341(): JalankanBlokTahap "UP", 341, "E", 371: End Sub
Public Sub tombolall341(): JalankanBlokTahap "ALL", 341, "E", 371: End Sub
Public Sub tombolclear341(): JalankanBlokTahap "CLEAR", 341, "E", 371: End Sub
Public Sub tombolup372(): JalankanBlokTahap "UP", 372, "E", 402: End Sub
Public Sub tombolall372(): JalankanBlokTahap "ALL", 372, "E", 402: End Sub
Public Sub tombolclear372(): JalankanBlokTahap "CLEAR", 372, "E", 402: End Sub
Public Sub tombolup403(): JalankanBlokTahap "UP", 403, "E", 433: End Sub
Public Sub tombolall403(): JalankanBlokTahap "ALL", 403, "E", 433: End Sub
Public Sub tombolclear403(): JalankanBlokTahap "CLEAR", 403, "E", 433: End Sub
Public Sub tombolup434(): JalankanBlokTahap "UP", 434, "E", 464: End Sub
Public Sub tombolall434(): JalankanBlokTahap "ALL", 434, "E", 464: End Sub
Public Sub tombolclear434(): JalankanBlokTahap "CLEAR", 434, "E", 464: End Sub
Public Sub tombolup465(): JalankanBlokTahap "UP", 465, "E", 495: End Sub
Public Sub tombolall465(): JalankanBlokTahap "ALL", 465, "E", 495: End Sub
Public Sub tombolclear465(): JalankanBlokTahap "CLEAR", 465, "E", 495: End Sub
Public Sub tombolup496(): JalankanBlokTahap "UP", 496, "E", 526: End Sub
Public Sub tombolall496(): JalankanBlokTahap "ALL", 496, "E", 526: End Sub
Public Sub tombolclear496(): JalankanBlokTahap "CLEAR", 496, "E", 526: End Sub
Public Sub tombolup527(): JalankanBlokTahap "UP", 527, "H", 561: End Sub
Public Sub tombolall527(): JalankanBlokTahap "ALL", 527, "H", 561: End Sub
Public Sub tombolclear527(): JalankanBlokTahap "CLEAR", 527, "H", 561: End Sub
Public Sub tombolup562(): JalankanBlokTahap "UP", 562, "H", 596: End Sub
Public Sub tombolall562(): JalankanBlokTahap "ALL", 562, "H", 596: End Sub
Public Sub tombolclear562(): JalankanBlokTahap "CLEAR", 562, "H", 596: End Sub
Public Sub tombolup597(): JalankanBlokTahap "UP", 597, "H", 631: End Sub
Public Sub tombolall597(): JalankanBlokTahap "ALL", 597, "H", 631: End Sub
Public Sub tombolclear597(): JalankanBlokTahap "CLEAR", 597, "H", 631: End Sub
Public Sub tombolup632(): JalankanBlokTahap "UP", 632, "H", 666: End Sub
Public Sub tombolall632(): JalankanBlokTahap "ALL", 632, "H", 666: End Sub
Public Sub tombolclear632(): JalankanBlokTahap "CLEAR", 632, "H", 666: End Sub
Public Sub tombolup667(): JalankanBlokTahap "UP", 667, "H", 701: End Sub
Public Sub tombolall667(): JalankanBlokTahap "ALL", 667, "H", 701: End Sub
Public Sub tombolclear667(): JalankanBlokTahap "CLEAR", 667, "H", 701: End Sub
Public Sub tombolup702(): JalankanBlokTahap "UP", 702, "H", 736: End Sub
Public Sub tombolall702(): JalankanBlokTahap "ALL", 702, "H", 736: End Sub
Public Sub tombolclear702(): JalankanBlokTahap "CLEAR", 702, "H", 736: End Sub
Public Sub tombolup737(): JalankanBlokTahap "UP", 737, "H", 771: End Sub
Public Sub tombolall737(): JalankanBlokTahap "ALL", 737, "H", 771: End Sub
Public Sub tombolclear737(): JalankanBlokTahap "CLEAR", 737, "H", 771: End Sub
Public Sub tombolup772(): JalankanBlokTahap "UP", 772, "H", 806: End Sub
Public Sub tombolall772(): JalankanBlokTahap "ALL", 772, "H", 806: End Sub
Public Sub tombolclear772(): JalankanBlokTahap "CLEAR", 772, "H", 806: End Sub
Public Sub tombolup807(): JalankanBlokTahap "UP", 807, "H", 841: End Sub
Public Sub tombolall807(): JalankanBlokTahap "ALL", 807, "H", 841: End Sub
Public Sub tombolclear807(): JalankanBlokTahap "CLEAR", 807, "H", 841: End Sub
Public Sub tombolup842(): JalankanBlokTahap "UP", 842, "H", 876: End Sub
Public Sub tombolall842(): JalankanBlokTahap "ALL", 842, "H", 876: End Sub
Public Sub tombolclear842(): JalankanBlokTahap "CLEAR", 842, "H", 876: End Sub
Public Sub tombolup878(): JalankanBlokTahap "UP", 878, "H", 912: End Sub
Public Sub tombolall878(): JalankanBlokTahap "ALL", 878, "H", 912: End Sub
Public Sub tombolclear878(): JalankanBlokTahap "CLEAR", 878, "H", 912: End Sub
Public Sub tombolup913(): JalankanBlokTahap "UP", 913, "H", 947: End Sub
Public Sub tombolall913(): JalankanBlokTahap "ALL", 913, "H", 947: End Sub
Public Sub tombolclear913(): JalankanBlokTahap "CLEAR", 913, "H", 947: End Sub
Public Sub tombolup948(): JalankanBlokTahap "UP", 948, "H", 982: End Sub
Public Sub tombolall948(): JalankanBlokTahap "ALL", 948, "H", 982: End Sub
Public Sub tombolclear948(): JalankanBlokTahap "CLEAR", 948, "H", 982: End Sub
Public Sub tombolup983(): JalankanBlokTahap "UP", 983, "H", 1017: End Sub
Public Sub tombolall983(): JalankanBlokTahap "ALL", 983, "H", 1017: End Sub
Public Sub tombolclear983(): JalankanBlokTahap "CLEAR", 983, "H", 1017: End Sub
Public Sub tombolup1018(): JalankanBlokTahap "UP", 1018, "H", 1052: End Sub
Public Sub tombolall1018(): JalankanBlokTahap "ALL", 1018, "H", 1052: End Sub
Public Sub tombolclear1018(): JalankanBlokTahap "CLEAR", 1018, "H", 1052: End Sub
Public Sub tombolup1053(): JalankanBlokTahap "UP", 1053, "H", 1087: End Sub
Public Sub tombolall1053(): JalankanBlokTahap "ALL", 1053, "H", 1087: End Sub
Public Sub tombolclear1053(): JalankanBlokTahap "CLEAR", 1053, "H", 1087: End Sub
Public Sub tombolup1088(): JalankanBlokTahap "UP", 1088, "H", 1122: End Sub
Public Sub tombolall1088(): JalankanBlokTahap "ALL", 1088, "H", 1122: End Sub
Public Sub tombolclear1088(): JalankanBlokTahap "CLEAR", 1088, "H", 1122: End Sub
Public Sub tombolup1123(): JalankanBlokTahap "UP", 1123, "H", 1157: End Sub
Public Sub tombolall1123(): JalankanBlokTahap "ALL", 1123, "H", 1157: End Sub
Public Sub tombolclear1123(): JalankanBlokTahap "CLEAR", 1123, "H", 1157: End Sub
Public Sub tombolup1158(): JalankanBlokTahap "UP", 1158, "H", 1192: End Sub
Public Sub tombolall1158(): JalankanBlokTahap "ALL", 1158, "H", 1192: End Sub
Public Sub tombolclear1158(): JalankanBlokTahap "CLEAR", 1158, "H", 1192: End Sub
Public Sub tombolup1193(): JalankanBlokTahap "UP", 1193, "H", 1227: End Sub
Public Sub tombolall1193(): JalankanBlokTahap "ALL", 1193, "H", 1227: End Sub
Public Sub tombolclear1193(): JalankanBlokTahap "CLEAR", 1193, "H", 1227: End Sub
Public Sub tombolup1229(): JalankanBlokTahap "UP", 1229, "E", 1254: End Sub
Public Sub tombolall1229(): JalankanBlokTahap "ALL", 1229, "E", 1254: End Sub
Public Sub tombolclear1229(): JalankanBlokTahap "CLEAR", 1229, "E", 1254: End Sub

' Menjalankan UP untuk semua blok di TAHAP I dan TAHAP II.
' Dipanggil setelah sheet TAHAP dikunci (lewat KunciSheetDinamis), supaya pengaturan UP tidak tertimpa.
Public Sub RerapkanUpTahap()
    Dim nm As Variant, ws As Worksheet, wasProt As Boolean
    Dim starts As Variant, i As Long, s As Long, pola As String, e As Long

    starts = Array(217, 248, 279, 310, 341, 372, 403, 434, 465, 496, _
                   527, 562, 597, 632, 667, 702, 737, 772, 807, 842, _
                   878, 913, 948, 983, 1018, 1053, 1088, 1123, 1158, 1193, 1229)

    For Each nm In Array("TAHAP I", "TAHAP II")
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        wasProt = ws.ProtectContents
        If wasProt Then
            If Not BukaSheetAman(ws) Then GoTo LanjutSheet
        End If

        AturExcelTahapCepat True
        If ws.AutoFilterMode Then ws.AutoFilterMode = False

        For i = LBound(starts) To UBound(starts)
            s = starts(i)
            If s <= 496 Then
                pola = "E": e = s + 30
            ElseIf s <= 1193 Then
                pola = "H": e = s + 34
            Else
                pola = "E": e = 1254
            End If
            UpBlokTahap ws, pola, s, e
            If s = 878 Then Tangani877Tahap ws, "UP"
        Next i

        AturExcelTahapCepat False
        If wasProt Then KunciSheetAman ws
LanjutSheet:
    Next nm
End Sub
