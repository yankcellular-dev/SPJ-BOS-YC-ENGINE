Attribute VB_Name = "modLogoUpload"
Option Explicit

'==================================================================

Private Const NAMA_SHAPE_LOGO1 As String = "SubLogo1"
Private Const NAMA_SHAPE_LOGO2 As String = "SubLogo2"
Private Const NAMA_SHEET_MASTER As String = "menu6"

' --- Ukuran terkunci (cm) ---
Private Const MASTER_LEBAR_CM As Double = 4
Private Const MASTER_TINGGI_CM As Double = 4
Private Const SUB_LEBAR_CM As Double = 2.7
Private Const SUB_TINGGI_CM As Double = 2.7


'------------------------------------------------------------------
' SUB YANG DIPANGGIL TOMBOL
'------------------------------------------------------------------
Public Sub UploadLogo1()
    UploadLogoKeSemuaSheet NAMA_SHAPE_LOGO1
End Sub

Public Sub UploadLogo2()
    UploadLogoKeSemuaSheet NAMA_SHAPE_LOGO2
End Sub

Public Sub ClearLogo1()
    HapusLogoDiSemuaSheet NAMA_SHAPE_LOGO1
End Sub

Public Sub ClearLogo2()
    HapusLogoDiSemuaSheet NAMA_SHAPE_LOGO2
End Sub


'------------------------------------------------------------------
' Konversi cm ke point (satuan ukuran shape di Excel)
'------------------------------------------------------------------
Private Function CmKePoint(nilaiCm As Double) As Double
    CmKePoint = nilaiCm * 28.3464567
End Function

'------------------------------------------------------------------
' Tentukan ukuran target (terkunci) untuk sheet ws.
' menu6 = ukuran master, sheet lainnya = ukuran sub.
'------------------------------------------------------------------
Private Sub GetUkuranTarget(ws As Worksheet, ByRef targetW As Double, ByRef targetH As Double)
    If StrComp(ws.Name, NAMA_SHEET_MASTER, vbTextCompare) = 0 Then
        targetW = CmKePoint(MASTER_LEBAR_CM)
        targetH = CmKePoint(MASTER_TINGGI_CM)
    Else
        targetW = CmKePoint(SUB_LEBAR_CM)
        targetH = CmKePoint(SUB_TINGGI_CM)
    End If
End Sub


'------------------------------------------------------------------
' Daftar nama shape BAKU (tetap, persis) yang termasuk 1 grup logo.
' namaDasar di sini adalah NAMA_SHAPE_LOGO1 ("SubLogo1") atau
' NAMA_SHAPE_LOGO2 ("SubLogo2") -> dipetakan ke daftar nama shape
' yang boleh dipakai untuk kop ke-1 dan kop ke-2 di 1 sheet.
' Kalau nanti butuh kop ke-3, tinggal tambah 1 nama lagi di sini.
'------------------------------------------------------------------
Private Function DaftarNamaCocok(namaDasar As String) As Variant
    Select Case namaDasar
        Case NAMA_SHAPE_LOGO1
            DaftarNamaCocok = Array("SubLogo1", "SubLogo3")
        Case NAMA_SHAPE_LOGO2
            DaftarNamaCocok = Array("SubLogo2", "SubLogo4")
        Case Else
            DaftarNamaCocok = Array(namaDasar)
    End Select
End Function

'------------------------------------------------------------------
' Cek apakah nama shape "cocok" dengan grup namaDasar target.
' Cocok kalau namanya PERSIS SAMA (case-insensitive) dengan salah
' satu nama baku di DaftarNamaCocok.
'------------------------------------------------------------------
Private Function NamaShapeCocok(namaShp As String, namaDasar As String) As Boolean
    Dim daftar As Variant
    daftar = DaftarNamaCocok(namaDasar)

    Dim i As Long
    For i = LBound(daftar) To UBound(daftar)
        If StrComp(namaShp, CStr(daftar(i)), vbTextCompare) = 0 Then
            NamaShapeCocok = True
            Exit Function
        End If
    Next i

    NamaShapeCocok = False
End Function

'------------------------------------------------------------------
' Kumpulkan SEMUA shape di sheet ws yang namanya cocok dengan
' namaDasar (lihat NamaShapeCocok). Bisa lebih dari 1 shape.
'------------------------------------------------------------------
Private Function CariSemuaShapeCocok(ws As Worksheet, namaDasar As String) As Collection
    Dim hasil As New Collection
    Dim shp As Shape

    For Each shp In ws.Shapes
        If NamaShapeCocok(shp.Name, namaDasar) Then
            hasil.Add shp
        End If
    Next shp

    Set CariSemuaShapeCocok = hasil
End Function

' Helper kecil supaya bisa cast Variant -> Shape dengan rapi
Private Function CType(item As Variant) As Shape
    Set CType = item
End Function


'------------------------------------------------------------------
' PROSES UPLOAD
'------------------------------------------------------------------
Private Sub UploadLogoKeSemuaSheet(namaShape As String)
    Dim pathGambar As Variant, ws As Worksheet, daftarShape As Collection
    Dim item As Variant, jumlah As Long, gagal As String
    Dim evAsal As Boolean, scrAsal As Boolean, wasProt As Boolean

    pathGambar = Application.GetOpenFilename( _
        "File Gambar (*.jpg;*.jpeg;*.png;*.gif;*.bmp),*.jpg;*.jpeg;*.png;*.gif;*.bmp", , _
        "Pilih Logo untuk " & namaShape)
    If pathGambar = False Then Exit Sub

    evAsal = Application.EnableEvents
    scrAsal = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Pulih

    For Each ws In ThisWorkbook.Worksheets
        Set daftarShape = CariSemuaShapeCocok(ws, namaShape)
        If daftarShape.Count > 0 Then
            wasProt = ws.ProtectContents
            If wasProt Then
                If Not BukaSheetAman(ws) Then
                    gagal = gagal & "- " & ws.Name & " (proteksi tidak bisa dibuka)" & vbCrLf
                    GoTo LanjutSheet
                End If
            End If
            For Each item In daftarShape
                On Error Resume Next
                TerapkanGambarKeSatuShape ws, CType(item), CStr(pathGambar)
                If Err.Number <> 0 Then
                    gagal = gagal & "- " & ws.Name & ": " & Err.Description & vbCrLf
                    Err.Clear
                Else
                    jumlah = jumlah + 1
                End If
                On Error GoTo Pulih
            Next item
            If wasProt Then KunciSheetAman ws
        End If
LanjutSheet:
    Next ws

Selesai:
    Application.EnableEvents = evAsal
    Application.ScreenUpdating = scrAsal
    MsgBox "Logo berhasil diupload ke " & jumlah & " shape (basis nama """ & namaShape & """)." & _
           IIf(Len(gagal) > 0, vbCrLf & vbCrLf & "Gagal:" & vbCrLf & gagal, ""), vbInformation, "Upload Logo"
    Exit Sub

Pulih:
    gagal = gagal & "Error " & Err.Number & ": " & Err.Description & vbCrLf
    On Error Resume Next
    If Not ws Is Nothing Then
        If wasProt And ws.ProtectContents = False Then KunciSheetAman ws
    End If
    On Error GoTo 0
    Resume Selesai
End Sub

'------------------------------------------------------------------
Private Function BacaUkuranPixelPNG(pathFile As String) As Variant
    On Error GoTo GagalBaca

    Dim ff As Integer
    Dim header(0 To 23) As Byte

    ff = FreeFile
    Open pathFile For Binary Access Read As #ff
    If LOF(ff) < 24 Then
        Close #ff
        Exit Function
    End If
    Get #ff, 1, header
    Close #ff

    ' Signature PNG resmi: 137 80 78 71 13 10 26 10 ("\x89PNG\r\n\x1a\n")
    If header(0) <> 137 Or header(1) <> 80 Or header(2) <> 78 Or header(3) <> 71 Then
        Exit Function   ' bukan file PNG -> Empty, nanti fallback
    End If


    Dim w As Long, h As Long
    w = CLng(header(16)) * 16777216 + CLng(header(17)) * 65536 + CLng(header(18)) * 256 + CLng(header(19))
    h = CLng(header(20)) * 16777216 + CLng(header(21)) * 65536 + CLng(header(22)) * 256 + CLng(header(23))

    If w > 0 And h > 0 Then
        BacaUkuranPixelPNG = Array(w, h)
    End If
    Exit Function

GagalBaca:
    On Error GoTo 0
    ' Biarkan Empty -> pemanggil akan fallback ke cara lama
End Function


Private Sub TerapkanGambarKeSatuShape(ws As Worksheet, shp As Shape, pathGambar As String)
    Dim namaAsli As String
    namaAsli = shp.Name

    Dim pusatX As Double, pusatY As Double
    pusatX = shp.Left + shp.Width / 2
    pusatY = shp.Top + shp.Height / 2
    shp.Delete

    Dim targetW As Double, targetH As Double
    GetUkuranTarget ws, targetW, targetH

    Dim L As Double, t As Double
    L = pusatX - targetW / 2
    t = pusatY - targetH / 2

    Dim pic As Shape
    Set pic = ws.Shapes.AddPicture(pathGambar, msoFalse, msoTrue, L, t, -1, -1)

    Dim ukuranPx As Variant
    ukuranPx = BacaUkuranPixelPNG(pathGambar)

    Dim aspekAsli As Double
    Dim pakaiAspekPixel As Boolean
    pakaiAspekPixel = False

    If Not IsEmpty(ukuranPx) Then
        aspekAsli = CDbl(ukuranPx(0)) / CDbl(ukuranPx(1))   ' width/height dari PIXEL asli
        pakaiAspekPixel = True
    End If

    pic.LockAspectRatio = msoFalse   ' kita atur manual, tidak andalkan auto-lock Excel

    If pakaiAspekPixel Then
        If targetW / aspekAsli <= targetH Then
            pic.Width = targetW
            pic.Height = targetW / aspekAsli
        Else
            pic.Height = targetH
            pic.Width = targetH * aspekAsli
        End If
    Else
        ' Fallback: cara lama, pakai ukuran yang dibaca Excel
        Dim rasio As Double
        rasio = Application.WorksheetFunction.Min(targetW / pic.Width, targetH / pic.Height)
        pic.LockAspectRatio = msoTrue
        pic.Width = pic.Width * rasio
    End If

    pic.Left = L + (targetW - pic.Width) / 2
    pic.Top = t + (targetH - pic.Height) / 2

    pic.Placement = xlFreeFloating

    pic.Name = namaAsli
End Sub


'------------------------------------------------------------------
' PROSES CLEAR
'------------------------------------------------------------------
Private Sub HapusLogoDiSemuaSheet(namaShape As String)
    Dim ws As Worksheet
    Dim wsAwal As Worksheet
    Dim jumlahShapeKena As Long
    jumlahShapeKena = 0

    Set wsAwal = ActiveSheet
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each ws In ThisWorkbook.Worksheets
        Dim daftarShape As Collection
        Set daftarShape = CariSemuaShapeCocok(ws, namaShape)

        If daftarShape.count > 0 Then
            ws.Activate

            Dim item As Variant
            For Each item In daftarShape
                KembalikanSatuKePlaceholder ws, CType(item)
                jumlahShapeKena = jumlahShapeKena + 1
            Next item
        End If
    Next ws

    wsAwal.Activate
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Logo berhasil dihapus dari " & jumlahShapeKena & _
           " shape (basis nama """ & namaShape & """).", vbInformation, "Clear Logo"
End Sub

Private Sub KembalikanSatuKePlaceholder(ws As Worksheet, shp As Shape)
    Dim namaAsli As String
    namaAsli = shp.Name

    Dim pusatX As Double, pusatY As Double
    pusatX = shp.Left + shp.Width / 2
    pusatY = shp.Top + shp.Height / 2
    shp.Delete

    Dim targetW As Double, targetH As Double
    GetUkuranTarget ws, targetW, targetH

    Dim kotak As Shape
    Set kotak = ws.Shapes.AddShape(msoShapeRectangle, pusatX - targetW / 2, pusatY - targetH / 2, targetW, targetH)
    kotak.Fill.visible = msoFalse
    kotak.Line.visible = msoFalse
    kotak.Placement = xlFreeFloating   ' aman di-set di sini, tidak ada rasio yang bergantung ke ukuran kotak
    kotak.Name = namaAsli
End Sub
' Membuat sheet yang punya KOP dan LOGO terlihat.
' Struktur workbook dibuka dulu (karena terkunci), lalu dikunci lagi setelah selesai.
' Proteksi tiap sheet dibuka dengan BukaSheetAman.
Public Sub TampilkanSheetKopLogo()
    Dim daftar As Variant, nama As Variant, ws As Worksheet
    Dim gagal As String, jumlah As Long, strukturTerkunci As Boolean

    daftar = Array("abeks-t1", "abpeks-t1", "abeks-t2", "abpeks-t2", _
                   "sk-jan", "sk-feb", "sk-mar", "sk-apr", "sk-mei", "sk-jun", _
                   "sk-jul", "sk-ags", "sk-sep", "sk-okt", "sk-nov", "sk-des", _
                   "bafisik", "spb-bukuprint", "spb-print")

    strukturTerkunci = ThisWorkbook.ProtectStructure
    If strukturTerkunci Then
        On Error Resume Next
        ThisWorkbook.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD()
        On Error GoTo 0
        If ThisWorkbook.ProtectStructure Then
            MsgBox "Struktur workbook tidak bisa dibuka. Tidak ada sheet yang diubah.", vbCritical
            Exit Sub
        End If
    End If

    For Each nama In daftar
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        On Error GoTo 0
        If ws Is Nothing Then
            gagal = gagal & "- " & nama & " (sheet tidak ditemukan)" & vbCrLf
        Else
            On Error Resume Next
            ws.visible = xlSheetVisible
            If Err.Number <> 0 Then
                gagal = gagal & "- " & nama & " (" & Err.Description & ")" & vbCrLf
                Err.Clear
            ElseIf Not BukaSheetAman(ws) Then
                gagal = gagal & "- " & nama & " (proteksi sheet tidak bisa dibuka)" & vbCrLf
            Else
                jumlah = jumlah + 1
            End If
            On Error GoTo 0
        End If
    Next nama

    If strukturTerkunci Then ThisWorkbook.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD(), Structure:=True

    MsgBox "Ditampilkan: " & jumlah & " sheet." & _
           IIf(Len(gagal) > 0, vbCrLf & vbCrLf & "Gagal:" & vbCrLf & gagal, ""), vbInformation
End Sub

' Mengubah rumus kop dari =menu6!$F$7 menjadi =IF(menu6!$F$7="","",menu6!$F$7)
' Hanya sel yang rumusnya persis sama dengan pola lama yang diubah. Sel lain tidak disentuh.


Public Sub PerbaikiRumusKopSheet()
    Dim daftarC As Variant, daftarA As Variant, nama As Variant
    Dim ws As Worksheet, i As Long, wasProt As Boolean, jumlah As Long
    Dim lama As String, baru As String

    daftarC = Array("abeks-t1", "abpeks-t1", "abeks-t2", "abpeks-t2", _
                    "sk-jan", "sk-feb", "sk-mar", "sk-apr", "sk-mei", "sk-jun", _
                    "sk-jul", "sk-ags", "sk-sep", "sk-okt", "sk-nov", "sk-des")
    daftarA = Array("bafisik", "spb-bukuprint", "spb-print", "SPbuku")

    For Each nama In daftarC
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        wasProt = ws.ProtectContents
        If wasProt Then
            If Not BukaSheetAman(ws) Then GoTo LanjutC
        End If
        For i = 1 To 6
            lama = "=menu6!$F$" & (6 + i)
            If ws.Cells(i, 3).Formula = lama Then
                baru = "=IF(menu6!$F$" & (6 + i) & "="""","""",menu6!$F$" & (6 + i) & ")"
                ws.Cells(i, 3).Formula = baru
                jumlah = jumlah + 1
            End If
        Next i
        If wasProt Then KunciSheetAman ws
LanjutC:
    Next nama

    For Each nama In daftarA
        Set ws = ThisWorkbook.Worksheets(CStr(nama))
        wasProt = ws.ProtectContents
        If wasProt Then
            If Not BukaSheetAman(ws) Then GoTo LanjutA
        End If
        For i = 1 To 6
            lama = "=menu6!F" & (6 + i)
            If ws.Cells(i, 1).Formula = lama Then
                baru = "=IF(menu6!F" & (6 + i) & "="""","""",menu6!F" & (6 + i) & ")"
                ws.Cells(i, 1).Formula = baru
                jumlah = jumlah + 1
            End If
        Next i
        If wasProt Then KunciSheetAman ws
LanjutA:
    Next nama

    MsgBox "Rumus kop diperbaiki: " & jumlah & " sel.", vbInformation
End Sub
