Attribute VB_Name = "MAppSecurity"
Option Explicit

Public Const GATE_SHEET_NAME As String = "MakroSH"
Public IsMaintenanceMode As Boolean

Private fastModeDepth As Long
Private savedScreenUpdating As Boolean
Private savedEnableEvents As Boolean
Private savedCalculation As XlCalculation
Public gSidebarAktif As Boolean
Public Const MODE_DEV As Boolean = True   ' True = proteksi otomatis mati

Public Sub AktifkanSidebar()
    gSidebarAktif = True
End Sub

Public Sub NonaktifkanSidebar()
    gSidebarAktif = False
    gGrupTerbuka = 0
    MatikanSidebarIkutScroll           ' <-- tambahkan baris ini
End Sub

' Dipanggil di awal setiap makro sidebar.
Public Function SidebarBolehDipakai() As Boolean
    If gSidebarAktif And Len(gLastUID) > 0 Then
        SidebarBolehDipakai = True
    Else
        SidebarBolehDipakai = False
        MsgBox "Silakan login terlebih dahulu untuk menggunakan menu ini.", _
               vbExclamation, "Akses ditolak"
    End If
End Function
Private Function PentingSheetNames() As Variant
    PentingSheetNames = Array( _
        "Dashboard", _
        "menu1", "menu2", "menu3", "menu4", "menu5", "menu6", "menu7", "menu8", _
        "TAHAP I", "TAHAP II", _
        "BridgeState", _
        "U-jan", "U-feb", "U-mar", "U-apr", "U-mei", "U-jun", _
        "U-jul", "U-ags", "U-sep", "U-okt", "U-nov", "U-des")
End Function

Public Function IsPentingSheet(ByVal sheetName As String) As Boolean
    Dim item As Variant
    For Each item In PentingSheetNames()
        If StrComp(sheetName, CStr(item), vbTextCompare) = 0 Then
            IsPentingSheet = True
            Exit Function
        End If
    Next item
End Function

' Semua sheet dianggap sheet aplikasi, KECUALI gerbang
Private Function IsAppSheet(ByVal sheetName As String) As Boolean
    IsAppSheet = (StrComp(sheetName, GATE_SHEET_NAME, vbTextCompare) <> 0)
End Function

' Sheet data internal: selalu VeryHidden, walau termasuk sheet penting
Public Function IsInternalOnlySheet(ByVal sheetName As String) As Boolean
    IsInternalOnlySheet = (StrComp(sheetName, "BridgeState", vbTextCompare) = 0)
End Function

'====================================================
' MODE CEPAT (nested-safe)
'====================================================
Private Sub FastModeOn()
    If fastModeDepth = 0 Then
        savedScreenUpdating = Application.ScreenUpdating
        savedEnableEvents = Application.EnableEvents
        savedCalculation = Application.Calculation
    End If
    fastModeDepth = fastModeDepth + 1

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

Private Sub FastModeOff()
    fastModeDepth = fastModeDepth - 1
    If fastModeDepth <= 0 Then
        fastModeDepth = 0
        Application.Calculation = savedCalculation
        Application.EnableEvents = savedEnableEvents
        Application.ScreenUpdating = savedScreenUpdating
    End If
End Sub

'====================================================
' SUMBER TUNGGAL PASSWORD
'====================================================
' Password dinamis dari BridgeState. Kosong kalau belum aktivasi.
Private Function PwDinamis() As String
    Dim UID As String, npsn As String
    On Error Resume Next
    UID = Trim$(ThisWorkbook.Sheets("BridgeState").Range("A2").Value)
    npsn = Trim$(ThisWorkbook.Sheets("BridgeState").Range("B2").Value)
    On Error GoTo 0
    If Len(UID) = 0 Or Len(npsn) = 0 Then Exit Function
    PwDinamis = BuildSheetPassword(UCase$(UID), npsn)
End Function

Private Function PwDefault() As String
    PwDefault = DEFAULT_DEFAULT_SHEET_PWD
End Function

' Satu-satunya aturan: password BENAR untuk sebuah sheet
Public Function PwUntukSheet(ByVal ws As Worksheet) As String
    If IsPentingSheet(ws.Name) Then
        PwUntukSheet = PwDinamis()
    Else
        PwUntukSheet = PwDefault()
    End If
End Function

' Password yang SALAH menurut aturan (hanya untuk memulihkan sheet
' yang terkunci keliru; sheet langsung dikunci ulang dengan password benar)
Private Function PwSalahUntukSheet(ByVal ws As Worksheet) As String
    If IsPentingSheet(ws.Name) Then
        PwSalahUntukSheet = PwDefault()
    Else
        PwSalahUntukSheet = PwDinamis()
    End If
End Function
Private Sub CatatLog(ByVal jenis As String, ByVal namaSheet As String, ByVal ket As String)
    ' log dimatikan (aktifkan lagi hanya saat diagnosa)
End Sub

' Coba unprotect dengan satu password. TRUE jika sheet jadi tidak terproteksi.
Private Function CobaBuka(ByVal ws As Worksheet, ByVal pw As String) As Boolean
    If Len(pw) = 0 Then Exit Function
    On Error Resume Next
    ws.Unprotect Password:=pw
    On Error GoTo 0
    CobaBuka = Not ws.ProtectContents
End Function
Public Function BukaSheetAman(ByVal ws As Worksheet) As Boolean
    Dim wsAsal As Worksheet
    On Error Resume Next
    Set wsAsal = ActiveSheet
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    If Not ws.ProtectContents Then
        BukaSheetAman = True
        Exit Function
    End If

    If CobaBuka(ws, PwUntukSheet(ws)) Then
        BukaSheetAman = True
    ElseIf CobaBuka(ws, PwSalahUntukSheet(ws)) Then
        CatatLog "pulih", ws.Name, "terkunci dengan password salah, dibuka untuk dikunci ulang"
        BukaSheetAman = True
    Else
        CatatLog "gagal", ws.Name, "tidak bisa dibuka dengan password apa pun"
    End If

    KembalikanSheetAktif wsAsal
End Function

Public Function KunciSheetAman(ByVal ws As Worksheet) As Boolean
    Dim pw As String, penting As Boolean
    Dim wsAsal As Worksheet

    If ws Is Nothing Then Exit Function

    On Error Resume Next
    Set wsAsal = ActiveSheet
    On Error GoTo 0

    pw = PwUntukSheet(ws)
    If Len(pw) = 0 Then
        CatatLog "gagal", ws.Name, "uid/npsn kosong (belum aktivasi), tidak dikunci"
        Exit Function
    End If

    If Not BukaSheetAman(ws) Then
        CatatLog "gagal", ws.Name, "tidak bisa dibuka, proteksi tidak diubah"
        Exit Function
    End If

    penting = IsPentingSheet(ws.Name)
    ws.Protect Password:=pw, DrawingObjects:=Not PanelAda(ws, "panelsidebar"), _
               UserInterfaceOnly:=False, AllowFiltering:=penting

    KunciSheetAman = ws.ProtectContents
    If KunciSheetAman Then
        CatatLog "ok", ws.Name, IIf(penting, "dinamis", "default") & " terkunci"
    Else
        CatatLog "gagal", ws.Name, "protect gagal"
    End If

    KembalikanSheetAktif wsAsal
End Function

Private Sub KembalikanSheetAktif(ByVal wsAsal As Worksheet)
    On Error Resume Next
    If Not wsAsal Is Nothing Then
        If ActiveSheet.Name <> wsAsal.Name Then wsAsal.Activate
    End If
    On Error GoTo 0
End Sub

' Wrapper untuk pemanggil lama
Public Sub BukaSheetDinamis(ByVal ws As Worksheet)
    Call BukaSheetAman(ws)
End Sub

Public Sub KunciSheetDinamis(ByVal ws As Worksheet)
    Call KunciSheetAman(ws)
    ' Setelah sheet TAHAP dikunci, pengaturan UP dijalankan ulang (supaya tidak tertimpa menu)
    If ws.Name = "TAHAP I" Or ws.Name = "TAHAP II" Then RerapkanUpTahap
End Sub

'====================================================
' Kunci SEMUA sheet aplikasi sesuai aturan.
' UID dan npsn tidak dipakai lagi (sumbernya BridgeState).
'====================================================
Public Sub ProtectAllAppSheets(ByVal UID As String, ByVal npsn As String)
    Dim ws As Worksheet, Gagal As String
    FastModeOn
    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then
            If Not KunciSheetAman(ws) Then Gagal = Gagal & ws.Name & ", "
        End If
    Next ws
    FastModeOff

    If Len(Gagal) > 0 Then
        MsgBox "Sheet berikut gagal dikunci: " & Left$(Gagal, Len(Gagal) - 2), vbCritical
    End If
End Sub

'====================================================
' Buka SEMUA sheet aplikasi. TRUE hanya jika semua berhasil.
' Pemanggil WAJIB cek hasilnya sebelum menghapus data apa pun.
'====================================================
Public Function UnprotectAllAppSheets(ByVal UID As String, ByVal npsn As String, _
                                       Optional ByRef failList As String = "") As Boolean
    Dim ws As Worksheet, allOk As Boolean

    allOk = True
    failList = ""

    FastModeOn
    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then
            If Not BukaSheetAman(ws) Then
                allOk = False
                failList = failList & ws.Name & ", "
            End If
        End If
    Next ws
    FastModeOff

    If Len(failList) > 0 Then failList = Left$(failList, Len(failList) - 2)
    UnprotectAllAppSheets = allOk
End Function
Public Sub MarkSecured(ByVal UID As String, ByVal npsn As String)
    Dim val As String, prop As DocumentProperty

    If Len(UID) > 0 And Len(npsn) > 0 Then
        val = "AKTIF: " & UID & " / " & npsn & " -- " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    Else
        val = "DEFAULT (belum aktivasi) -- " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    End If

    On Error Resume Next
    Set prop = Nothing
    Set prop = ThisWorkbook.CustomDocumentProperties("LastSecuredState")
    If prop Is Nothing Then
        ThisWorkbook.CustomDocumentProperties.Add _
            Name:="LastSecuredState", LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:=val
    Else
        prop.Value = val
    End If
    On Error GoTo 0
End Sub

'====================================================
' VISIBILITY SHEET
'====================================================
Public Sub HideAllExceptDashboard()
    Dim ws As Worksheet
    FastModeOn

    On Error Resume Next
    ThisWorkbook.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo 0

    For Each ws In ThisWorkbook.Worksheets
        On Error Resume Next
        If StrComp(ws.Name, "Dashboard", vbTextCompare) = 0 Then
            If ws.visible <> xlSheetVisible Then ws.visible = xlSheetVisible
        Else
            If ws.visible <> xlSheetVeryHidden Then ws.visible = xlSheetVeryHidden
        End If
        On Error GoTo 0
    Next ws

    On Error Resume Next
    If StrComp(ActiveSheet.Name, "Dashboard", vbTextCompare) <> 0 Then _
        ThisWorkbook.Sheets("Dashboard").Activate
    On Error GoTo 0

    On Error Resume Next
    ThisWorkbook.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, Structure:=True
    On Error GoTo 0

    FastModeOff
End Sub

Public Sub HideAllAppSheetsExceptGate()
    Dim ws As Worksheet
    
    FastModeOn
    ThisWorkbook.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    ThisWorkbook.Sheets(GATE_SHEET_NAME).visible = xlSheetVisible
    ThisWorkbook.Sheets(GATE_SHEET_NAME).Activate
    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then ws.visible = xlSheetVeryHidden
    Next ws
    ThisWorkbook.Sheets(GATE_SHEET_NAME).visible = xlSheetVisible
    ThisWorkbook.Sheets(GATE_SHEET_NAME).Activate
    ThisWorkbook.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, Structure:=True
    FastModeOff
End Sub

' Dipanggil SETELAH login sukses
Public Sub ShowAllAppSheets(Optional ByVal activateSheetName As String = "Dashboard")
    Dim ws As Worksheet
    FastModeOn

    On Error Resume Next
    ThisWorkbook.Unprotect Password:=DEFAULT_DEFAULT_SHEET_PWD
    On Error GoTo 0

    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then
            On Error Resume Next
            If IsInternalOnlySheet(ws.Name) Then
                ws.visible = xlSheetVeryHidden
            Else
                ws.visible = xlSheetVisible
            End If
            On Error GoTo 0
        End If
    Next ws

    On Error Resume Next
    ThisWorkbook.Sheets(GATE_SHEET_NAME).visible = xlSheetVeryHidden
    ThisWorkbook.Sheets(activateSheetName).Activate
    On Error GoTo 0

    On Error Resume Next
    ThisWorkbook.Protect Password:=DEFAULT_DEFAULT_SHEET_PWD, Structure:=True
    On Error GoTo 0

    FastModeOff
End Sub
Public Sub ProtectAllAppSheetsWithDefault()
    Dim ws As Worksheet, Gagal As String, penting As Boolean
    FastModeOn
    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then
            penting = IsPentingSheet(ws.Name)
            ' Sheet non-penting yang sudah terkunci: LEWATI
            If Not (ws.ProtectContents And Not penting) Then
                If Not KunciSheetSesuaiLogin(ws) Then Gagal = Gagal & ws.Name & ", "
            End If
        End If
    Next ws
    FastModeOff

    If Len(Gagal) > 0 Then
        MsgBox "Sheet berikut gagal dikunci: " & Left$(Gagal, Len(Gagal) - 2), vbCritical
    End If
End Sub

Private Function KunciSheetSesuaiLogin(ByVal ws As Worksheet) As Boolean
    Dim pw As String, penting As Boolean, dinamis As String

    penting = IsPentingSheet(ws.Name)
    dinamis = PwDinamis()                       ' kosong kalau belum login

    If penting And Len(dinamis) > 0 Then
        pw = dinamis                            ' sudah login: sheet penting SELALU sandi dinamis
    Else
        pw = PwDefault()                        ' sheet lain, atau belum login
    End If

    ' Buka dulu (dengan sandi benar, atau pemulihan dari sandi salah)
    If Not BukaSheetAman(ws) Then Exit Function

    On Error Resume Next
    ws.Protect Password:=pw, UserInterfaceOnly:=True, _
               AllowFormattingCells:=False, AllowSorting:=False, _
               AllowFiltering:=penting
    On Error GoTo 0

    KunciSheetSesuaiLogin = ws.ProtectContents
End Function
Public Sub KunciSheetBelumTerkunci()
    Dim ws As Worksheet, pw As String, penting As Boolean
    FastModeOn
    For Each ws In ThisWorkbook.Worksheets
        If IsAppSheet(ws.Name) Then
            If Not ws.ProtectContents Then                 ' hanya yang sedang terbuka
                penting = IsPentingSheet(ws.Name)
                pw = PwUntukSheet(ws)                      ' dinamis untuk sheet penting (setelah login)
                If Len(pw) = 0 Then pw = PwDefault()       ' belum login: sandi default
                On Error Resume Next
                ws.Protect Password:=pw, UserInterfaceOnly:=True, _
                           AllowFormattingCells:=False, AllowSorting:=False, _
                           AllowFiltering:=penting
                On Error GoTo 0
            End If
        End If
    Next ws
    FastModeOff
End Sub

