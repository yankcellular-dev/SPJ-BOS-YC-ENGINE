Attribute VB_Name = "modkwitansi"
Option Explicit

' ============================================================
' Navigasi Next / Prev kwitansi (berlaku untuk semua sheet kw-XXX)
'
' Aturan:
'   sheet kw-jan  -> data dari U-jan
'   sheet kw-feb  -> data dari U-feb
'   ...
'   sheet kw-des  -> data dari U-des
'
' Yang diubah: sel G2 (No. Bukti) pada sheet aktif.
' Daftar No. Bukti: kolom D pada U-XXX, baris 3 s.d. 54.
' Baris kosong dilewati.
' ============================================================

Private Const AWALAN_KW As String = "kw-"
Private Const AWALAN_DATA As String = "U-"
Private Const CELL_KEY As String = "G2"
Private Const BARIS_AWAL As Long = 3
Private Const BARIS_AKHIR As Long = 54

Public Sub KwNext()
    PindahKwitansi 1
End Sub

Public Sub KwPrev()
    PindahKwitansi -1
End Sub

Private Sub PindahKwitansi(ByVal arah As Long)
    Dim wsKw As Worksheet, wsData As Worksheet
    Dim namaKw As String, namaData As String
    Dim arr As Variant
    Dim i As Long, posSekarang As Long, posBaru As Long
    Dim sekarang As String

    ' 1. Pastikan sheet aktif adalah sheet kw-XXX
    Set wsKw = ActiveSheet
    namaKw = wsKw.Name
    If LCase$(Left$(namaKw, Len(AWALAN_KW))) <> AWALAN_KW Then
        MsgBox "Tombol ini hanya bisa dipakai di sheet kw-XXX." & vbCrLf & _
               "Sheet aktif: " & namaKw, vbExclamation
        Exit Sub
    End If

    ' 2. Tentukan sheet data: kw-jan -> U-jan
    namaData = AWALAN_DATA & Mid$(namaKw, Len(AWALAN_KW) + 1)
    On Error Resume Next
    Set wsData = ThisWorkbook.Worksheets(namaData)
    On Error GoTo 0
    If wsData Is Nothing Then
        MsgBox "Sheet data '" & namaData & "' untuk '" & namaKw & "' tidak ditemukan!", vbCritical
        Exit Sub
    End If

    ' 3. Ambil daftar No. Bukti sekali saja (ringan)
    arr = wsData.Range("D" & BARIS_AWAL & ":D" & BARIS_AKHIR).Value

    ' 4. Cari posisi No. Bukti yang sedang tampil di G2
    sekarang = Trim$(CStr(wsKw.Range(CELL_KEY).Value))
    posSekarang = 0
    If sekarang <> "" Then
        For i = 1 To UBound(arr, 1)
            If Trim$(CStr(arr(i, 1))) = sekarang Then
                posSekarang = i
                Exit For
            End If
        Next i
    End If

    ' 5. Cari posisi berikutnya / sebelumnya yang tidak kosong
    posBaru = 0
    If arah > 0 Then
        For i = posSekarang + 1 To UBound(arr, 1)
            If Trim$(CStr(arr(i, 1))) <> "" Then
                posBaru = i
                Exit For
            End If
        Next i
        If posBaru = 0 Then
            MsgBox "Sudah di data terakhir.", vbInformation
            Exit Sub
        End If
    Else
        If posSekarang = 0 Then posSekarang = UBound(arr, 1) + 1
        For i = posSekarang - 1 To 1 Step -1
            If Trim$(CStr(arr(i, 1))) <> "" Then
                posBaru = i
                Exit For
            End If
        Next i
        If posBaru = 0 Then
            MsgBox "Sudah di data pertama.", vbInformation
            Exit Sub
        End If
    End If

    ' 6. Tulis No. Bukti baru ke G2 (sel ini tidak terkunci, jadi aman walau sheet diproteksi)
    wsKw.Range(CELL_KEY).Value = Trim$(CStr(arr(posBaru, 1)))
End Sub
Public Sub KwQuickPrint()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    If LCase$(Left$(ws.Name, Len(AWALAN_KW))) <> AWALAN_KW Then
        MsgBox "Tombol cetak ini hanya bisa dipakai di sheet kw-XXX." & vbCrLf & _
               "Sheet aktif: " & ws.Name, vbExclamation
        Exit Sub
    End If

    If Trim$(ws.PageSetup.PrintArea) = "" Then
        MsgBox "Print Area " & ws.Name & " belum diatur." & vbCrLf & _
               "Blok area kwitansi, lalu Page Layout > Print Area > Set Print Area.", vbExclamation
        Exit Sub
    End If

    If Trim$(CStr(ws.Range(CELL_KEY).Value)) = "" Then
        MsgBox "No. Bukti (G2) masih kosong, tidak ada yang dicetak.", vbExclamation
        Exit Sub
    End If

    ws.PrintOut Copies:=1, Collate:=True
End Sub

Public Sub KwPreview()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    If LCase$(Left$(ws.Name, Len(AWALAN_KW))) <> AWALAN_KW Then
        MsgBox "Tombol preview ini hanya bisa dipakai di sheet kw-XXX." & vbCrLf & _
               "Sheet aktif: " & ws.Name, vbExclamation
        Exit Sub
    End If

    If Trim$(ws.PageSetup.PrintArea) = "" Then
        MsgBox "Print Area " & ws.Name & " belum diatur.", vbExclamation
        Exit Sub
    End If

    If Trim$(CStr(ws.Range(CELL_KEY).Value)) = "" Then
        MsgBox "No. Bukti (G2) masih kosong, tidak ada yang dipreview.", vbExclamation
        Exit Sub
    End If

    ws.PrintOut Preview:=True
End Sub
' ============================================================
' Tombol URAIAN: buka sheet U-xxx sesuai sheet kw-xxx yang aktif
' (kw-jan -> U-jan, kw-feb -> U-feb, ..., kw-des -> U-des)
' ============================================================
Public Sub KwBukaUraian()
    Dim namaKw As String

    namaKw = ActiveSheet.Name
    If LCase$(Left$(namaKw, Len(AWALAN_KW))) <> AWALAN_KW Then
        MsgBox "Tombol ini hanya bisa dipakai di sheet kw-XXX." & vbCrLf & _
               "Sheet aktif: " & namaKw, vbExclamation
        Exit Sub
    End If

    BukaSheet AWALAN_DATA & Mid$(namaKw, Len(AWALAN_KW) + 1)
End Sub
' ============================================================
' Tombol di sheet U-xxx: buka sheet kw-xxx yang sesuai
' (U-jan -> kw-jan, U-feb -> kw-feb, ..., U-des -> kw-des)
' ============================================================
Public Sub UBukaKw()
    Dim namaU As String

    namaU = ActiveSheet.Name
    If LCase$(Left$(namaU, Len(AWALAN_DATA))) <> LCase$(AWALAN_DATA) Then
        MsgBox "Tombol ini hanya bisa dipakai di sheet U-xxx." & vbCrLf & _
               "Sheet aktif: " & namaU, vbExclamation
        Exit Sub
    End If

    BukaSheet AWALAN_KW & Mid$(namaU, Len(AWALAN_DATA) + 1)
End Sub
Public Sub SkBukaPayroll()
    Dim kode As String

    kode = Mid$(ActiveSheet.Name, 4)
    If kode = "sept" Then kode = "sep"
    If InStr(1, "|jan|feb|mar|apr|mei|jun|jul|ags|sep|okt|nov|des|", "|" & kode & "|") = 0 Then
        MsgBox "Tombol ini hanya untuk sheet sk-jan sampai sk-des.", vbExclamation
        Exit Sub
    End If

    BukaSheet "p-" & kode
End Sub

Public Sub SkBukaUraian()
    Dim kode As String

    kode = Mid$(ActiveSheet.Name, 4)
    If kode = "sept" Then kode = "sep"
    If InStr(1, "|jan|feb|mar|apr|mei|jun|jul|ags|sep|okt|nov|des|", "|" & kode & "|") = 0 Then
        MsgBox "Tombol ini hanya untuk sheet sk-jan sampai sk-des.", vbExclamation
        Exit Sub
    End If

    BukaSheet AWALAN_DATA & kode
End Sub
Public Sub SkQuickPrint()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    If SkIndeksBulan(ws.Name) = 0 Then
        MsgBox "Tombol ini hanya untuk sheet sk-jan sampai sk-des.", vbExclamation
        Exit Sub
    End If
    If Trim$(ws.PageSetup.PrintArea) = "" Then
        MsgBox "Print Area " & ws.Name & " belum diatur.", vbExclamation
        Exit Sub
    End If

    Application.Dialogs(xlDialogPrint).Show
End Sub

Public Sub SkSimpanPDF()
    Dim ws As Worksheet, idx As Long
    Dim sekolah As String, tahunAjar As String, bulan As String
    Dim fileName As String, fullPath As Variant

    Set ws = ActiveSheet

    If SkIndeksBulan(ws.Name) = 0 Then
        MsgBox "Tombol ini hanya untuk sheet sk-jan sampai sk-des.", vbExclamation
        Exit Sub
    End If
    If Trim$(ws.PageSetup.PrintArea) = "" Then
        MsgBox "Print Area " & ws.Name & " belum diatur.", vbExclamation
        Exit Sub
    End If

    idx = SkIndeksBulan(ws.Name)
    bulan = SkNamaBulanPanjang(idx)

    sekolah = UCase$(Trim$(ThisWorkbook.Worksheets("menu1").Range("E6").Value))
    tahunAjar = Left$(Trim$(ThisWorkbook.Worksheets("menu1").Range("E8").Value), 4)

    fileName = "Surat Kuasa " & sekolah & " Bulan " & StrConv(bulan, vbProperCase) & _
               " Th. " & tahunAjar & ".pdf"
    fileName = SkBersihNamaFile(fileName)

    fullPath = Application.GetSaveAsFilename(InitialFileName:=fileName, _
                    FileFilter:="PDF Files (*.pdf), *.pdf")
    If fullPath = False Then Exit Sub

    On Error GoTo Gagal
    ws.ExportAsFixedFormat Type:=xlTypePDF, fileName:=CStr(fullPath), _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=False
    On Error GoTo 0

    MsgBox fileName & vbCrLf & "berhasil disimpan sebagai PDF di:" & vbCrLf & fullPath, _
           vbInformation, "Sukses!"
    Exit Sub

Gagal:
    MsgBox "Gagal menyimpan PDF:" & vbCrLf & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Function SkBersihNamaFile(ByVal nama As String) As String
    Dim karakter As Variant, k As Variant
    karakter = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each k In karakter
        nama = Replace(nama, k, "")
    Next k
    SkBersihNamaFile = nama
End Function
Private Function SkIndeksBulan(ByVal nama As String) As Long
    Dim suffix As String, i As Long
    Dim bln As Variant
    bln = Array("jan", "feb", "mar", "apr", "mei", "jun", "jul", "ags", "sep", "okt", "nov", "des")

    SkIndeksBulan = 0
    If LCase$(Left$(nama, 3)) <> "sk-" Then Exit Function
    suffix = LCase$(Mid$(nama, 4))
    For i = 0 To 11
        If suffix = bln(i) Then
            SkIndeksBulan = i + 1
            Exit Function
        End If
    Next i
End Function

Private Function SkNamaBulanPanjang(ByVal idx As Long) As String
    Dim nama As Variant
    nama = Array("JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", _
                 "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER")
    SkNamaBulanPanjang = nama(idx - 1)
End Function


Public Sub SkPerbaikiSemua()
    Dim bln As Variant, nama As Variant, i As Long
    Dim ws As Worksheet, wasProt As Boolean
    Dim namaSheet As String, dirubah As String, dilewati As String
    Dim shp As Shape
    bln = Array("jan", "feb", "mar", "apr", "mei", "jun", "jul", "ags", "sep", "okt", "nov", "des")
    nama = Array("JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", _
                 "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER")

    If MsgBox("Perbaiki C33/E33 dan ganti nama tombol URAIAN, QUICK PRINT, PAYROLL, " & _
              "dan SIMPAN di sk-jan s.d. sk-des?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    For i = 0 To 11
        namaSheet = "sk-" & bln(i)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(namaSheet)
        On Error GoTo 0

        If ws Is Nothing Then
            dilewati = dilewati & namaSheet & " (tidak ada) "
        Else
            SkPasangLampiran ws
            If BukaProteksi(ws, wasProt) Then
                
                For Each shp In ws.Shapes
                    ProsesTombolSk shp, UCase$(nama(i)), bln(i)
                Next shp
                TutupProteksi ws, wasProt
                dirubah = dirubah & namaSheet & " "
            Else
                dilewati = dilewati & namaSheet & " (proteksi gagal) "
            End If
        End If
    Next i

    MsgBox "Diperbarui di: " & IIf(Len(dirubah) > 0, dirubah, "(tidak ada)") & vbCrLf & _
           "Dilewati: " & IIf(Len(dilewati) > 0, dilewati, "(tidak ada)"), vbInformation
End Sub

Private Sub ProsesTombolSk(ByVal shp As Shape, ByVal bulanCaps As String, ByVal kode As String)
    Dim gi As Shape

    If shp.Type = msoGroup Then
        For Each gi In shp.GroupItems
            UbahTombolSK gi, bulanCaps, kode
        Next gi
    Else
        UbahTombolSK shp, bulanCaps, kode
    End If
End Sub

Private Sub UbahTombolSK(ByVal gi As Shape, ByVal bulanCaps As String, ByVal kode As String)
    Dim t As String, kodeCaps As String

    If Not (gi.Name Like "uraian-tw1*" Or gi.Name Like "sk*") Then Exit Sub

    t = TeksShape(gi)
    If t = "" Then Exit Sub

    If InStr(1, t, "BELANJA", vbTextCompare) > 0 Or InStr(1, t, "TW", vbTextCompare) > 0 Then Exit Sub

    kodeCaps = UCase$(kode)

    If Left$(t, 6) = "URAIAN" Then
        gi.Name = "skuraian"
        gi.TextFrame.Characters.text = "URAIAN " & bulanCaps
    ElseIf Left$(t, 7) = "PAYROLL" Then
        gi.Name = "skpayroll"
        gi.TextFrame.Characters.text = "PAYROLL " & kodeCaps
    ElseIf InStr(1, t, "QUICK", vbTextCompare) > 0 Then
        gi.Name = "skquick"
    ElseIf Left$(t, 6) = "SIMPAN" Then
        gi.Name = "sksimpan"
    End If
End Sub
Public Sub RenameTombolSK()
    Dim ws As Worksheet, sh As Shape, gi As Shape
    Dim bulanPanjang As Variant, bulanPendek As Variant
    Dim t As String, teks As String, namaBaru As String
    Dim idx As Long, wasProt As Boolean
    Dim sukses As String, Gagal As String, jml As Long

    bulanPanjang = Array("JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", _
                         "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER")
    bulanPendek = Array("JAN", "FEB", "MAR", "APR", "MEI", "JUN", _
                        "JUL", "AGS", "SEP", "OKT", "NOV", "DES")

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    For Each ws In ThisWorkbook.Worksheets
        If HasGrup23(ws) Then
            idx = CariBulan(ws, bulanPanjang)
            If idx > 0 Then
                If Not BukaProteksi(ws, wasProt) Then
                    Gagal = Gagal & ws.Name & " (proteksi)" & vbCrLf
                Else
                    For Each sh In ws.Shapes
                        If sh.Name = "Grup 23" And sh.Type = msoGroup Then
                            For Each gi In sh.GroupItems
                                If Left$(gi.Name, 10) = "uraian-tw1" Then
                                    t = TeksShape(gi)
                                    namaBaru = ""
                                    teks = ""
                                    Select Case t
                                        Case "URAIAN"
                                            namaBaru = "skuraian"
                                            teks = "URAIAN " & bulanPendek(idx - 1)
                                        Case "QUICK"
                                            namaBaru = "skquick"
                                        Case "PAYROLL"
                                            namaBaru = "skpayroll"
                                            teks = "PAYROLL " & bulanPendek(idx - 1)
                                        Case "SIMPAN"
                                            namaBaru = "sksimpan"
                                    End Select
                                    If namaBaru <> "" Then
                                        gi.Name = namaBaru
                                        If teks <> "" Then gi.TextFrame.Characters.text = teks
                                        jml = jml + 1
                                    End If
                                End If
                            Next gi
                        End If
                    Next sh
                    TutupProteksi ws, wasProt
                    sukses = sukses & ws.Name & ", "
                End If
            End If
        End If
    Next ws

        Application.ScreenUpdating = True
    Application.EnableEvents = True

    Dim pesan As String
    pesan = "Shape diganti: " & jml & vbCrLf
    If Len(sukses) > 2 Then
        pesan = pesan & "Sheet: " & Left$(sukses, Len(sukses) - 2) & vbCrLf
    End If
    If Len(Gagal) > 0 Then
        pesan = pesan & "Gagal:" & vbCrLf & Gagal
    End If

    MsgBox pesan, vbInformation, "Rename Tombol SK"
End Sub

Private Function TeksShape(s As Shape) As String
    On Error Resume Next
    TeksShape = UCase$(Trim$(s.TextFrame.Characters.text))
    If Err.Number <> 0 Then TeksShape = ""
    On Error GoTo 0
End Function

Private Function HasGrup23(ws As Worksheet) As Boolean
    Dim sh As Shape
    For Each sh In ws.Shapes
        If sh.Name = "Grup 23" And sh.Type = msoGroup Then
            HasGrup23 = True
            Exit Function
        End If
    Next sh
End Function

Private Function CariBulan(ws As Worksheet, bulanPanjang As Variant) As Long
    Dim sh As Shape, t As String, i As Long
    For Each sh In ws.Shapes
        t = TeksShape(sh)
        For i = 0 To 11
            If t = bulanPanjang(i) Then
                CariBulan = i + 1
                Exit Function
            End If
        Next i
    Next sh
End Function

Public Sub PerbaikiSuratKuasaC33E33()
    Dim bulan As Variant, i As Long, ws As Worksheet, p As String
    Dim fc As String, fE As String, wasProt As Boolean
    Dim sukses As String, Gagal As String

    bulan = Array("jan", "feb", "mar", "apr", "mei", "jun", "jul", "ags", "sep", "okt", "nov", "des")

    For i = LBound(bulan) To UBound(bulan)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets("sk-" & bulan(i))
        On Error GoTo 0

        p = "p-" & bulan(i)

        If ws Is Nothing Or Not SheetAda(p) Then
            Gagal = Gagal & "sk-" & bulan(i) & " (sheet tidak ditemukan)" & vbCrLf
        Else
            fc = "=IF(COUNTIF('" & p & "'!$AE$2:$AE$500,'" & p & "'!$G$2)=0,""BELUM DISIMPAN"",COUNTIF('" & p & "'!$AE$2:$AE$500,'" & p & "'!$G$2))"
            fE = "=IF(COUNTIF('" & p & "'!$AE$2:$AE$500,'" & p & "'!$G$2)=0,""BELUM DISIMPAN"",SUMIF('" & p & "'!$AE$2:$AE$500,'" & p & "'!$G$2,'" & p & "'!$AI$2:$AI$500))"

            If Not BukaProteksi(ws, wasProt) Then
                Gagal = Gagal & ws.Name & " (proteksi tidak bisa dibuka)" & vbCrLf
            Else
                ws.Range("C33").Formula = fc
                ws.Range("E33").Formula = fE
                TutupProteksi ws, wasProt
                sukses = sukses & ws.Name & ", "
            End If
        End If
    Next i

    Application.Calculate

    MsgBox "Berhasil diperbaiki: " & IIf(Len(sukses) > 2, Left(sukses, Len(sukses) - 2), "-") & vbCrLf & _
           IIf(Len(Gagal) > 0, vbCrLf & "Gagal:" & vbCrLf & Gagal, ""), vbInformation, "Perbaikan Surat Kuasa"
End Sub

Private Function SheetAda(nama As String) As Boolean
    Dim s As Worksheet
    On Error Resume Next
    Set s = ThisWorkbook.Worksheets(nama)
    SheetAda = Not s Is Nothing
    On Error GoTo 0
End Function

