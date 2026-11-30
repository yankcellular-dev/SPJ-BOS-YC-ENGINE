Attribute VB_Name = "ModuleAwal"
Option Explicit

Private gPantauAktif As Boolean
Private gSheetFSTerakhir As String
Private gJadwalPantau As Date
Public sheetAktif As String
Private isBukaSheetRunning As Boolean   ' letakkan di bagian atas module (module-level)

Public Sub BukaSheet(ByVal namaSheet As String)

    Dim wsTarget As Worksheet

    If isBukaSheetRunning Then Exit Sub
    isBukaSheetRunning = True

    On Error GoTo ErrHandler

    '====================================================
    ' CARI SHEET
    '====================================================
    Set wsTarget = Nothing

    On Error Resume Next
    Set wsTarget = ThisWorkbook.Sheets(namaSheet)
    On Error GoTo ErrHandler

    If wsTarget Is Nothing Then
        MsgBox "Sheet '" & namaSheet & "' tidak ditemukan.", _
               vbCritical, "Error"
        GoTo CleanExit
    End If

    If ActiveSheet.Name = namaSheet Then
        GoTo CleanExit
    End If

    '====================================================
    ' MATIKAN SEMENTARA
    '====================================================
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    'DisplayAlerts tidak wajib untuk membuka sheet.
    'Jadi jangan digunakan di sini karena justru menjadi sumber error.
    
    '====================================================
    ' BUKA PROTEKSI STRUKTUR WORKBOOK
    '====================================================
    On Error Resume Next
    ThisWorkbook.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    '====================================================
    ' PASTIKAN SHEET TERLIHAT
    '====================================================
    If wsTarget.visible <> xlSheetVisible Then
        wsTarget.visible = xlSheetVisible
    End If

    '====================================================
    ' AKTIFKAN SHEET
    '====================================================
      wsTarget.Activate
  Call TerapkanFullscreenView(wsTarget)

    '====================================================
    ' KUNCI KEMBALI STRUKTUR WORKBOOK
    '====================================================
    On Error Resume Next

    ThisWorkbook.Protect _
        Password:=DEFAULT_DEFAULT_SHEET_PWD, _
        Structure:=True

    On Error GoTo ErrHandler

    '====================================================
    ' SIMPAN SHEET AKTIF
    '====================================================
    sheetAktif = namaSheet


CleanExit:

    '====================================================
    ' PEMULIHAN WAJIB AMAN
    '====================================================
    On Error Resume Next

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    'JANGAN paksa DisplayAlerts = True
    'karena DisplayAlerts adalah sumber error sebelumnya.

    isBukaSheetRunning = False

    On Error GoTo 0

    Exit Sub


ErrHandler:

    Dim nomorError As Long
    Dim pesanError As String

    nomorError = Err.Number
    pesanError = Err.Description

    'Pastikan kondisi Excel dipulihkan tanpa
    'memunculkan error kedua.
    On Error Resume Next

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    isBukaSheetRunning = False

    On Error GoTo 0

    MsgBox "Gagal membuka sheet '" & namaSheet & "'" & vbCrLf & _
           "Error " & nomorError & ": " & pesanError, _
           vbCritical, "Error"

End Sub

Public Sub ProteksiSheet(ws As Worksheet)
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, _
        DrawingObjects:=True, _
        Contents:=True, _
        Scenarios:=True, _
        AllowFormattingCells:=True, _
        AllowFormattingColumns:=False, _
        AllowFormattingRows:=False, _
        AllowInsertingColumns:=True, _
        AllowInsertingRows:=True, _
        AllowInsertingHyperlinks:=True, _
        AllowDeletingColumns:=True, _
        AllowDeletingRows:=True, _
        AllowSorting:=True, _
        AllowFiltering:=True, _
        AllowUsingPivotTables:=True, _
        UserInterfaceOnly:=True

    ' hanya izinkan klik sel yang tidak terkunci
    ws.EnableSelection = xlUnlockedCells
End Sub

Sub TampilkanSemua()
    Call ShowAllAppSheets("dashboard")   ' tampilkan semua sheet aplikasi, aktifkan dashboard
End Sub

Sub Sembunyikan()
    Call HideAllExceptDashboard          ' sembunyikan semua KECUALI Beranda
End Sub
Sub AturNamaTombol()
    Dim btn As Button
    Set btn = ActiveSheet.Buttons("Button 1") ' Ganti "Button 1" dengan nama tombol kamu '
    'Mengambil teks dari sel tertentu, misalnya A1
    
    Dim teksBaru As String
    teksBaru = Range("A1").Value
    
    'Mengubah nama/tulisan tombol dengan teks dari sel
    btn.Caption = teksBaru
End Sub


Public Sub ClearData()
    Dim ws As Worksheet
    Dim firstResponse As VbMsgBoxResult
    Dim secondResponse As VbMsgBoxResult
    Dim rngAll As Range
    Dim rngConsts As Range
    Dim rngToClear As Range
    Dim cel As Range
    Dim excludeCols As Variant
    Dim exColsDict As Object
    Dim colName As Variant
    Dim colNum As Long

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("sc7")

    firstResponse = MsgBox("Apakah Anda yakin ingin membersihkan data? Data yang terhapus tidak bisa dikembalikan lagi", vbYesNo + vbQuestion, "Konfirmasi")
    If firstResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi pertama.", vbInformation, "Batal"
        Exit Sub
    End If

    secondResponse = MsgBox("Anda yakin ingin melanjutkan untuk membersihkan data? Ini tidak dapat dibatalkan.", vbYesNo + vbExclamation, "Konfirmasi 2")
    If secondResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi kedua.", vbInformation, "Batal"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' Lepas proteksi sementara
    On Error Resume Next
    ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    ' Rentang target awal
    Set rngAll = Union(ws.Range("C7:L107"), ws.Range("O7:JD106"))

    ' Daftar kolom yang harus dikecualikan (sebutkan huruf kolom)
    excludeCols = Array("R", "W", "AB", "AG", "AL", "AQ", "AV", "BA", "BF", "BK", "BP", "BU", "BZ", "CE", "CJ", "CO", "CT", "CY", "DD", "DI", "DN", "DS", "DX", "EC", "EH", "EM", "ER", "EW", "FB", "FG", "FL", "FQ", "FV", "GA", "GF", "GK", "GP", "GU", "GZ", "HE", "HJ", "HM", "HR", "MW", "JC")
    ' Catatan: pastikan daftar di atas sesuai urutan dan lengkap sampai JC; sesuaikan bila perlu

    ' Buat dictionary kolom excluded -> nomor kolom
    Set exColsDict = CreateObject("Scripting.Dictionary")
    For Each colName In excludeCols
        On Error Resume Next
        colNum = ws.Range(colName & "1").Column
        On Error GoTo ErrHandler
        If Not exColsDict.Exists(colNum) Then exColsDict.Add colNum, True
    Next colName

    ' Ambil sel konstanta di rngAll (jika ada)
    On Error Resume Next
    Set rngConsts = rngAll.SpecialCells(xlCellTypeConstants)
    If Err.Number <> 0 Then
        Err.Clear
    End If
    On Error GoTo ErrHandler

    ' Jika ada konstanta, filter berdasarkan kolom exclude
    If Not rngConsts Is Nothing Then
        For Each cel In rngConsts.Cells
            If Not exColsDict.Exists(cel.Column) Then
                If rngToClear Is Nothing Then
                    Set rngToClear = cel
                Else
                    Set rngToClear = Union(rngToClear, cel)
                End If
            End If
        Next cel
    End If

    ' Hapus isi konstanta yang aman untuk dihapus
    If Not rngToClear Is Nothing Then
        rngToClear.ClearContents
        MsgBox "Data konstanta berhasil dibersihkan kecuali kolom yang dikecualikan.", vbInformation, "Sukses"
    Else
        MsgBox "Tidak ada nilai konstanta yang aman untuk dibersihkan (atau seluruh konstanta ada di kolom yang dikecualikan).", vbInformation, "Info"
    End If

    ' Proteksi kembali sheet
    On Error Resume Next
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, UserInterfaceOnly:=False
    On Error GoTo ErrHandler

Cleanup2:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Terjadi kesalahan: " & Err.Description, vbCritical, "Error"
    Resume Cleanup2
End Sub

Public Sub ClearDatabuku()
    Dim ws As Worksheet
    Dim firstResponse As VbMsgBoxResult
    Dim secondResponse As VbMsgBoxResult
    Dim rngAll As Range
    Dim rngConsts As Range
    Dim rngToClear As Range
    Dim cel As Range
    Dim excludeCols As Variant
    Dim exColsDict As Object
    Dim colName As Variant
    Dim colNum As Long

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("stbuku")

    firstResponse = MsgBox("Apakah Anda yakin ingin membersihkan data? Data yang terhapus tidak bisa dikembalikan lagi", vbYesNo + vbQuestion, "Konfirmasi")
    If firstResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi pertama.", vbInformation, "Batal"
        Exit Sub
    End If

    secondResponse = MsgBox("Anda yakin ingin melanjutkan untuk membersihkan data? Ini tidak dapat dibatalkan.", vbYesNo + vbExclamation, "Konfirmasi 2")
    If secondResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi kedua.", vbInformation, "Batal"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' Lepas proteksi sementara
    On Error Resume Next
    ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    ' Rentang target awal
    Set rngAll = Union(ws.Range("C7:L107"), ws.Range("O7:JD106"))

    ' Daftar kolom yang harus dikecualikan (sebutkan huruf kolom)
    excludeCols = Array("R", "W", "AB", "AG", "AL", "AQ", "AV", "BA", "BF", "BK", "BP", "BU", "BZ", "CE", "CJ", "CO", "CT", "CY", "DD", "DI", "DN", "DS", "DX", "EC", "EH", "EM", "ER", "EW", "FB", "FG", "FL", "FQ", "FV", "GA", "GF", "GK", "GP", "GU", "GZ", "HE", "HJ", "HM", "HR", "MW", "JC")
    ' Catatan: pastikan daftar di atas sesuai urutan dan lengkap sampai JC; sesuaikan bila perlu

    ' Buat dictionary kolom excluded -> nomor kolom
    Set exColsDict = CreateObject("Scripting.Dictionary")
    For Each colName In excludeCols
        On Error Resume Next
        colNum = ws.Range(colName & "1").Column
        On Error GoTo ErrHandler
        If Not exColsDict.Exists(colNum) Then exColsDict.Add colNum, True
    Next colName

    ' Ambil sel konstanta di rngAll (jika ada)
    On Error Resume Next
    Set rngConsts = rngAll.SpecialCells(xlCellTypeConstants)
    If Err.Number <> 0 Then
        Err.Clear
    End If
    On Error GoTo ErrHandler

    ' Jika ada konstanta, filter berdasarkan kolom exclude
    If Not rngConsts Is Nothing Then
        For Each cel In rngConsts.Cells
            If Not exColsDict.Exists(cel.Column) Then
                If rngToClear Is Nothing Then
                    Set rngToClear = cel
                Else
                    Set rngToClear = Union(rngToClear, cel)
                End If
            End If
        Next cel
    End If

    ' Hapus isi konstanta yang aman untuk dihapus
    If Not rngToClear Is Nothing Then
        rngToClear.ClearContents
        MsgBox "Data konstanta berhasil dibersihkan kecuali kolom yang dikecualikan.", vbInformation, "Sukses"
    Else
        MsgBox "Tidak ada nilai konstanta yang aman untuk dibersihkan (atau seluruh konstanta ada di kolom yang dikecualikan).", vbInformation, "Info"
    End If

    ' Proteksi kembali sheet
    On Error Resume Next
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, UserInterfaceOnly:=False
    On Error GoTo ErrHandler

Cleanup2:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Terjadi kesalahan: " & Err.Description, vbCritical, "Error"
    Resume Cleanup2
End Sub

Public Sub ClearDatadbsp()
    Dim ws As Worksheet
    Dim firstResponse As VbMsgBoxResult
    Dim secondResponse As VbMsgBoxResult
    Dim rngConsts As Range

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("dbsp")

    firstResponse = MsgBox("Apakah Anda yakin ingin membersihkan data? Data yang terhapus tidak bisa dikembalikan lagi.", vbYesNo + vbQuestion, "Konfirmasi 1")
    If firstResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi pertama.", vbInformation, "Batal"
        Exit Sub
    End If

    secondResponse = MsgBox("Anda yakin ingin melanjutkan untuk membersihkan data? Ini tidak dapat dibatalkan.", vbYesNo + vbExclamation, "Konfirmasi 2")
    If secondResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi kedua.", vbInformation, "Batal"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    On Error Resume Next
    Set rngConsts = ws.Range("A4:AQ500").SpecialCells(xlCellTypeConstants)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo ErrHandler

    If Not rngConsts Is Nothing Then rngConsts.ClearContents

    On Error Resume Next
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, UserInterfaceOnly:=False
    On Error GoTo ErrHandler

    MsgBox "Data berhasil dibersihkan tanpa menghapus rumus.", vbInformation, "Sukses"

Cleanup3:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Terjadi kesalahan: " & Err.Description, vbCritical, "Error"
    Resume Cleanup3
End Sub

Public Sub ClearDatadbspbuku()
    Dim ws As Worksheet
    Dim firstResponse As VbMsgBoxResult
    Dim secondResponse As VbMsgBoxResult
    Dim rngConsts As Range

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("dbspbuku")

    firstResponse = MsgBox("Apakah Anda yakin ingin membersihkan data? Data yang terhapus tidak bisa dikembalikan lagi.", vbYesNo + vbQuestion, "Konfirmasi 1")
    If firstResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi pertama.", vbInformation, "Batal"
        Exit Sub
    End If

    secondResponse = MsgBox("Anda yakin ingin melanjutkan untuk membersihkan data? Ini tidak dapat dibatalkan.", vbYesNo + vbExclamation, "Konfirmasi 2")
    If secondResponse <> vbYes Then
        MsgBox "Proses dibatalkan pada konfirmasi kedua.", vbInformation, "Batal"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    On Error Resume Next
    Set rngConsts = ws.Range("A4:AQ500").SpecialCells(xlCellTypeConstants)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo ErrHandler

    If Not rngConsts Is Nothing Then rngConsts.ClearContents

    On Error Resume Next
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, UserInterfaceOnly:=False
    On Error GoTo ErrHandler

    MsgBox "Data berhasil dibersihkan tanpa menghapus rumus.", vbInformation, "Sukses"

Cleanup4:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Terjadi kesalahan: " & Err.Description, vbCritical, "Error"
    Resume Cleanup4
End Sub


Public Sub PaksaUnhideBarisKib()
    Dim ws As Worksheet
    Dim i As Long

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Sheets("kib")

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo ErrHandler

    ws.Rows("1:100").Hidden = False

    For i = 9 To 58
        ws.Rows(i).RowHeight = 15
    Next i

    On Error Resume Next
    ws.Outline.ShowLevels RowLevels:=8
    On Error GoTo ErrHandler

    On Error Resume Next
    ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, UserInterfaceOnly:=False
    On Error GoTo ErrHandler

    Application.ScreenUpdating = True
    Application.EnableEvents = True

    MsgBox "Baris 9 sampai 58 di sheet KIB sudah dipaksa tampil.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Terjadi kesalahan: " & Err.Description, vbCritical, "Error"
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub
     
     
     

' ===========================
' ?? RESET REGISTRASI OTOMATIS / MANUAL
' ===========================
Public Sub ResetRegistration()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("RegisterDB")
    On Error GoTo 0

    ' Jika sheet RegisterDB belum ada, buat baru
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        ws.Name = "RegisterDB"
    End If

    ' Nonaktifkan sementara untuk percepatan
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ws.Unprotect DEFAULT_DEFAULT_SHEET_PWD
    ws.Cells.Clear

    ' Header kolom
    ws.Range("A1:E1").Value = Array("HWID", "ProductKey", "UserName", "RegDate", "Attempts")

    ' Format header biar rapi
    With ws.Rows(1)
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(220, 230, 241)
    End With

    ws.Columns("A:E").ColumnWidth = 20
    ws.Protect DEFAULT_DEFAULT_SHEET_PWD
    ws.visible = xlSheetVeryHidden

    ' Simpan perubahan
    ThisWorkbook.Save

    ' Pulihkan pengaturan Excel
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.DisplayAlerts = True

    MsgBox "Registrasi berhasil direset dan dikembalikan ke default.", vbInformation, "Reset Registrasi"
End Sub


Sub ProtectSheetWithAllOptions()
    With ActiveSheet
        .Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, _
            DrawingObjects:=True, _
            Contents:=True, _
            Scenarios:=True, _
            AllowFormattingCells:=True, _
            AllowFormattingColumns:=True, _
            AllowFormattingRows:=True, _
            AllowInsertingColumns:=True, _
            AllowInsertingRows:=True, _
            AllowInsertingHyperlinks:=True, _
            AllowDeletingColumns:=True, _
            AllowDeletingRows:=True, _
            AllowSorting:=True, _
            AllowFiltering:=True, _
            AllowUsingPivotTables:=True, _
            UserInterfaceOnly:=True
    End With
End Sub
Public Sub UnprotectAllSheetsyank()
    Dim ws As Worksheet

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    Next ws
    On Error GoTo 0
    
    MsgBox "Semua sheet sudah di-unprotect.", vbInformation
End Sub



Sub UnhideAndUnprotectTargetSheets()
    Dim ws As Worksheet
    
    Application.ScreenUpdating = False
    
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like "AB-tk*" Or ws.Name Like "AB-pk*" Or _
           ws.Name Like "AB-db*" Or ws.Name Like "AB-pc*" Or _
           ws.Name Like "AB-st*" Or ws.Name Like "AB-tq*" Or _
           ws.Name Like "AB-to*" Then
           
            ' Unhide sheet
            ws.visible = xlSheetVisible
            
            ' Unprotect sheet
            On Error Resume Next
            ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
            On Error GoTo 0
        End If
    Next ws
    
    Application.ScreenUpdating = True
End Sub




Sub SembunyikanKolomTerakhirKosong()
    Dim ws As Worksheet
    Dim lastDataCol As Integer
    Dim lastCol As Integer
    Dim col As Integer
    Dim rng As Range
    
    Set ws = ThisWorkbook.Sheets("sc7") ' Ganti dengan nama sheet yang sesuai
    lastDataCol = 0
    lastCol = ws.Range("JC1").Column ' Kolom terakhir dalam rentang

    ' Cari kolom terakhir yang memiliki data di rentang O7:JC106
    For col = ws.Range("O1").Column To lastCol
        Set rng = ws.Range(ws.Cells(7, col), ws.Cells(106, col)) ' Periksa data di baris 7-106
        If Application.WorksheetFunction.CountA(rng) > 0 Then
            lastDataCol = col ' Simpan kolom terakhir yang berisi data
        End If
    Next col

    ' Sembunyikan kolom setelah kolom terakhir yang berisi data hingga JC
    If lastDataCol > 0 And lastDataCol < lastCol Then
        ws.Range(ws.Cells(1, lastDataCol + 1), ws.Cells(1, lastCol)).EntireColumn.Hidden = True
    End If
End Sub

Function MapText(ByVal txt As Variant) As Variant
    Dim ws As Worksheet, m As Variant, lastR As Long
    Dim arr() As String, s As String, i As Long, j As Long

    If IsError(txt) Then MapText = txt: Exit Function
    s = Trim$(CStr(txt))
    If s = "" Then MapText = "": Exit Function

    On Error GoTo Gagal
    Set ws = ThisWorkbook.Worksheets("map")
    lastR = ws.Cells(ws.Rows.count, "A").End(xlUp).Row
    m = ws.Range("A1:B" & lastR).Value        ' array 2 kolom, dibaca sekali

    arr = Split(StrConv(s, vbProperCase), " ")
    For i = LBound(arr) To UBound(arr)
        If arr(i) <> "" Then
            For j = 1 To UBound(m, 1)
                If CStr(m(j, 1)) <> "" Then
                    If StrComp(CStr(m(j, 1)), arr(i), vbTextCompare) = 0 Then
                        arr(i) = CStr(m(j, 2))
                        Exit For
                    End If
                End If
            Next j
        End If
    Next i

    MapText = "Kepala " & Join(arr, " ")
    Exit Function

Gagal:
    MapText = "Kepala " & s       ' kalau sheet map bermasalah, tetap tampil (tidak #VALUE!)
End Function
Public Sub EnsureUIOnly(ws As Worksheet)
    ' Pastikan proteksi sheet punya UserInterfaceOnly
    If ws.ProtectContents Then
        ws.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
        ws.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, _
                   UserInterfaceOnly:=True, _
                   AllowFiltering:=True
    End If
End Sub


Public Sub DeferredInit()
    LogDebugAwal "=== DeferredInit START ==="
    On Error GoTo SafeExit
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False

    'InitHideUnhide
    'LogDebugAwal "InitHideUnhide selesai"

SafeExit:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    If Err.Number <> 0 Then
        LogDebugAwal "DeferredInit Error: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If
    LogDebugAwal "=== DeferredInit END ==="
End Sub

Private Sub LogDebugAwal(ByVal msg As String)
    'Debug.Print msg
End Sub

Sub cekBeranda()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("dashboard")
    If ws Is Nothing Then
        MsgBox "Sheet 'Beranda' TIDAK ditemukan!"
    Else
        MsgBox "Sheet 'Beranda' ditemukan. CodeName: " & ws.CodeName
    End If
End Sub
Public Sub TerapkanFullscreenView(ByVal ws As Worksheet)
    On Error Resume Next
    If Not GetFullscreenFlag() Then Exit Sub

    Application.ScreenUpdating = False
    'Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
    'Application.DisplayFormulaBar = False
    'Application.DisplayStatusBar = False
    Application.WindowState = xlMaximized

    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .DisplayWorkbookTabs = False
        .Zoom = 100
    End With
TerapkanScrollbarSheet ws.Name
    Call TerapkanScrollAreaSaja(ws)
    Application.ScreenUpdating = True
    Err.Clear
End Sub
Public Sub KeluarBatal()
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    ThisWorkbook.Saved = True
    Application.Quit
End Sub
Public Sub FullscreenSetelahPindah()
    On Error Resume Next
    If GetFullscreenFlag() Then TerapkanFullscreenView ActiveSheet
    On Error GoTo 0
End Sub


' Dipanggil sekali setelah login sukses
Public Sub MulaiPantauFullscreen()
    gPantauAktif = True
    gSheetFSTerakhir = ""
    JadwalPantauFullscreen
End Sub

' Dipanggil saat workbook ditutup
Public Sub HentikanPantauFullscreen()
    gPantauAktif = False
    On Error Resume Next
    Application.OnTime EarliestTime:=gJadwalPantau, Procedure:="PantauSheetFullscreen", Schedule:=False
    On Error GoTo 0
End Sub

Private Sub JadwalPantauFullscreen()
    gJadwalPantau = Now + TimeSerial(0, 0, 1)
    On Error Resume Next
    Application.OnTime EarliestTime:=gJadwalPantau, Procedure:="PantauSheetFullscreen"
    On Error GoTo 0
End Sub

Public Sub PantauSheetFullscreen()
    Dim nm As String
    If gSedangUpdate Then Exit Sub
    If Not gPantauAktif Then Exit Sub

    On Error Resume Next
    If ActiveWorkbook.Name <> ThisWorkbook.Name Then
        gSheetFSTerakhir = ""
    ElseIf GetFullscreenFlag() Then
        nm = ActiveSheet.Name
        If nm <> gSheetFSTerakhir Then
            gSheetFSTerakhir = nm
            TerapkanFullscreenView ActiveSheet
        End If
    End If
    On Error GoTo 0

    JadwalPantauFullscreen
End Sub
Public Sub KembalikanUIAplikasi()
    On Error Resume Next
    If ActiveWorkbook Is Nothing Then Exit Sub
    If ActiveWorkbook.Name <> ThisWorkbook.Name Then Exit Sub
    Application.DisplayFullScreen = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",True)"
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    On Error GoTo 0
End Sub
