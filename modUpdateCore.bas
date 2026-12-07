Attribute VB_Name = "modUpdateCore"
Option Explicit

' ==========================================================================
' modUpdateCore v2 - logika update. Boleh diganti lewat GitHub kapan saja.
' PRINSIP: perubahan kode hanya dilakukan sebagai langkah TERAKHIR dari sebuah
' tick. Setiap tick menjadwalkan tick berikutnya SEBELUM mengubah kode, lalu
' keluar. Status disimpan di property dokumen (tidak ikut hilang saat reset).
' ==========================================================================
Private Const CORE_URL_DAFTAR As String = "https://raw.githubusercontent.com/yankcellular-dev/SPJ-BOS-YC-ENGINE/main/daftar_versi.txt"
Private Const CORE_URL_PATCH As String = "https://raw.githubusercontent.com/yankcellular-dev/SPJ-BOS-YC-ENGINE/main/patch_"
Private Const CORE_FOLDER_UJI As String = "D:\Claude Ai\uji_update\"
Public gErrUpdate As String
Private gHttpErr As String

' ---------- titik masuk: dipanggil bootstrap (lewat OnTime) ----------
Public Sub JalankanUpdateCore()
    Dim vLokal As String, daftar As Variant, vTarget As String, vBerikut As String


    If Len(GetProp("UpdFase")) > 0 Then
        If Not UpdateMacet() Then
            MsgBox "Update sedang berjalan. Tunggu sampai selesai.", vbInformation
            Exit Sub
        End If
        If MsgBox("Update sebelumnya terhenti (Excel atau laptop mungkin mati)." & vbCrLf & _
                  "Lanjutkan update ke versi " & GetProp("UpdVersi") & "?", vbYesNo + vbQuestion) <> vbYes Then
            SetProp "UpdFase", ""
            SetProp "UpdBusy", ""
            Exit Sub
        End If
        SetProp "UpdLine", "0"
        SetProp "UpdBusy", ""
        SetProp "UpdErr", ""
        SetProp "UpdFase", "jalan"
        JadwalTick
        Exit Sub
    End If

    On Error GoTo Gagal
    vLokal = CoreBacaVersi()
    daftar = CoreBacaDaftar()
    If Not IsArray(daftar) Then
        MsgBox "Tidak bisa mengambil daftar versi. Pastikan internet tersambung.", vbExclamation
        Exit Sub
    End If

    If Not CoreAdaDiDaftar(daftar, vLokal) Then
        MsgBox "Versi lokal " & vLokal & " tidak ada di daftar_versi.txt. Update dibatalkan.", vbCritical
        Exit Sub
    End If

    vTarget = daftar(UBound(daftar))
    If vLokal = vTarget Then
        MsgBox "Aplikasi sudah versi terbaru (" & vLokal & ").", vbInformation
        Exit Sub
    End If

    vBerikut = CoreVersiSesudah(daftar, vLokal)
    If MsgBox("Tersedia update dari " & vLokal & " ke " & vTarget & "." & vbCrLf & _
              "File dicadangkan dulu. Lanjutkan?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    ThisWorkbook.SaveCopyAs ThisWorkbook.path & "\cadangan_" & vLokal & "_" & _
                            Format(Now, "yyyymmdd_hhnnss") & ".xlsm"

    ' Simpan sesi login sebelum ada modul yang diganti
    SetProp "UpdSesiUID", CoreSesiUID()
    SetProp "UpdSesiAktif", CStr(CoreSesiAktif())
    SetProp "UpdTarget", vTarget
    SetProp "UpdVersi", vBerikut
    SetProp "UpdLine", "0"
    SetProp "UpdErr", ""
    SetProp "UpdBusy", ""
    SetProp "UpdFase", "jalan"

    JadwalTick
    Exit Sub
Gagal:
    MsgBox "Update gagal: " & Err.Description & " (" & Err.Number & ")", vbCritical
End Sub

' ---------- tick: satu langkah kecil per panggilan ----------
Public Sub LangkahUpdateCore()
    Dim teks As String, lines() As String, idx As Long, perintah As String
    Dim versi As String, target As String, daftar As Variant, nxt As String

    If GetProp("UpdFase") <> "jalan" Then Exit Sub
    If GetProp("UpdBusy") = "1" Then Exit Sub        ' tick lain sedang berjalan
    SetProp "UpdBusy", "1"

    On Error GoTo Gagal

    ' Jadwalkan tick berikutnya DULU, sebelum apa pun
    JadwalTick

    If Len(GetProp("UpdErr")) > 0 Then
        FinishGagal GetProp("UpdErr")
        GoTo Selesai
    End If

    versi = GetProp("UpdVersi")
    target = GetProp("UpdTarget")
    teks = CoreAmbil(CoreSumberPatch(versi))
    If Len(teks) = 0 Then
        SetProp "UpdErr", "Patch " & versi & " gagal diunduh"
        GoTo Selesai
    End If

    lines = CoreBarisPerintah(teks)
    idx = CLng(val(GetProp("UpdLine")))

    If idx > UBound(lines) Then
        ' Patch versi ini selesai: catat versi, lanjut ke versi berikutnya
        CoreTulisVersi versi
        SetProp "UpdLine", "0"
        daftar = CoreBacaDaftar()
        If Not IsArray(daftar) Then
            SetProp "UpdErr", "daftar versi tidak bisa dibaca ulang"
            GoTo Selesai
        End If
        nxt = CoreVersiSesudah(daftar, versi)
        If Len(nxt) = 0 Or versi = target Then
            FinishSukses target
        Else
            SetProp "UpdVersi", nxt
        End If
        GoTo Selesai
    End If

    ' Tandai langkah ini SEBELUM dijalankan, lalu jalankan.
    ' Langkah yang mengubah kode adalah yang terakhir dalam tick ini.
    perintah = lines(idx)
    SetProp "UpdLine", CStr(idx + 1)
    CoreJalankanSatuPerintah perintah
    If Len(gErrUpdate) > 0 Then SetProp "UpdErr", gErrUpdate

Selesai:
    SetProp "UpdBusy", ""
    Exit Sub
Gagal:
    SetProp "UpdErr", "tick: " & Err.Description
    SetProp "UpdBusy", ""
End Sub

Private Sub JadwalTick()
    SetProp "UpdTick", CStr(CDbl(Now))
    On Error Resume Next
    Application.OnTime Now + TimeValue("00:00:01"), "'" & ThisWorkbook.Name & "'!LangkahUpdateCore"
    On Error GoTo 0
End Sub

Private Sub FinishSukses(ByVal target As String)
    SetProp "UpdFase", ""
    CorePulihkanSesi GetProp("UpdSesiUID"), (GetProp("UpdSesiAktif") = "True")
    MsgBox "Update selesai sampai versi " & target & ". Aplikasi tetap berjalan, tidak perlu ditutup.", vbInformation
End Sub

Private Sub FinishGagal(ByVal sebab As String)
    Dim versi As String
    versi = CoreBacaVersi()
    SetProp "UpdFase", ""
    CorePulihkanSesi GetProp("UpdSesiUID"), (GetProp("UpdSesiAktif") = "True")
    MsgBox "Update belum lengkap. Berhenti di versi " & versi & "." & vbCrLf & _
           "Penyebab: " & sebab, vbExclamation
End Sub

' ---------- property dokumen (status tick) ----------
Private Function GetProp(ByVal nama As String) As String
    Dim p As Object
    On Error Resume Next
    Set p = ThisWorkbook.CustomDocumentProperties(nama)
    If Not p Is Nothing Then GetProp = CStr(p.Value)
    On Error GoTo 0
End Function

Private Sub SetProp(ByVal nama As String, ByVal v As String)
    Dim p As Object
    On Error Resume Next
    Set p = Nothing
    Set p = ThisWorkbook.CustomDocumentProperties(nama)
    If p Is Nothing Then
        ThisWorkbook.CustomDocumentProperties.Add Name:=nama, LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:=v
    Else
        p.Value = v
    End If
    On Error GoTo 0
End Sub

' ---------- versi ----------
Private Function CoreBacaVersi() As String
    Dim v As String
    v = GetProp("VersiAplikasi")
    If Len(v) = 0 Then
        On Error Resume Next
        v = CStr(ThisWorkbook.Worksheets("ttg").Range("ZZ1").Value)
        On Error GoTo 0
    End If
    CoreBacaVersi = v
End Function

Private Sub CoreTulisVersi(ByVal v As String)
    Dim ws As Worksheet, wasProt As Boolean
    SetProp "VersiAplikasi", v
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("ttg")
    wasProt = ws.ProtectContents
    If wasProt Then Application.Run "'" & ThisWorkbook.Name & "'!BukaSheetAman", ws
    ws.Range("ZZ1").Value = v
    If wasProt Then Application.Run "'" & ThisWorkbook.Name & "'!KunciSheetAman", ws
    On Error GoTo 0
    Application.DisplayAlerts = False
    ThisWorkbook.Save
    Application.DisplayAlerts = True
End Sub

Private Function CoreAdaDiDaftar(ByVal daftar As Variant, ByVal v As String) As Boolean
    Dim i As Long
    For i = LBound(daftar) To UBound(daftar)
        If daftar(i) = v Then CoreAdaDiDaftar = True: Exit Function
    Next i
End Function

Private Function CoreVersiSesudah(ByVal daftar As Variant, ByVal v As String) As String
    Dim i As Long
    For i = LBound(daftar) To UBound(daftar) - 1
        If daftar(i) = v Then CoreVersiSesudah = daftar(i + 1): Exit Function
    Next i
End Function

' ---------- sumber (folder uji atau GitHub) ----------
Private Function CoreAdaFile(ByVal nama As String) As Boolean
    On Error Resume Next
    CoreAdaFile = (Dir(CORE_FOLDER_UJI & nama) <> "")
    On Error GoTo 0
End Function

Private Function CoreBacaDaftar() As Variant
    Dim teks As String, baris() As String, hasil() As String, i As Long, n As Long, t As String
    Dim sumber As String
    If CoreAdaFile("daftar_versi.txt") Then
        sumber = "LOKAL:" & CORE_FOLDER_UJI & "daftar_versi.txt"
    Else
        sumber = CORE_URL_DAFTAR
    End If
    teks = CoreAmbil(sumber)
    If Len(teks) = 0 Then Exit Function
    baris = Split(Replace(teks, vbCr, ""), vbLf)
    ReDim hasil(0 To UBound(baris))
    For i = LBound(baris) To UBound(baris)
        t = Trim$(baris(i))
        If Len(t) > 0 Then
            hasil(n) = t
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    ReDim Preserve hasil(0 To n - 1)
    CoreBacaDaftar = hasil
End Function

Private Function CoreSumberPatch(ByVal v As String) As String
    If CoreAdaFile("patch_" & v & ".txt") Then
        CoreSumberPatch = "LOKAL:" & CORE_FOLDER_UJI & "patch_" & v & ".txt"
    Else
        CoreSumberPatch = CORE_URL_PATCH & v & ".txt"
    End If
End Function

Private Function CoreAmbil(ByVal sumber As String) As String
    Dim f As Integer, isi As String, x As Object, url As String
    gHttpErr = ""
    If LCase$(Left$(sumber, 6)) = "lokal:" Then
        On Error GoTo GagalBaca
        f = FreeFile
        Open Mid$(sumber, 7) For Binary Access Read As #f
        isi = Space$(LOF(f))
        Get #f, , isi
        Close #f
        CoreAmbil = isi
        Exit Function
GagalBaca:
        gHttpErr = "file lokal tidak bisa dibaca: " & Mid$(sumber, 7)
        On Error Resume Next
        Close #f
        On Error GoTo 0
        CoreAmbil = ""
        Exit Function
    End If

    url = sumber & "?t=" & Format(Now, "hhnnss")
    On Error Resume Next
    Set x = Nothing
    Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If x Is Nothing Then Set x = CreateObject("WinHttp.WinHttpRequest.5.1")
    On Error GoTo GagalHttp
    x.Open "GET", url, False
    x.Send
    If x.status = 200 Then
        CoreAmbil = x.responseText
    Else
        gHttpErr = "HTTP " & x.status & " pada " & sumber
    End If
    Exit Function
GagalHttp:
    gHttpErr = "koneksi gagal (" & Err.Number & " " & Err.Description & ") pada " & sumber
    CoreAmbil = ""
End Function

' Baris perintah patch (tanpa baris kosong dan komentar)
Private Function CoreBarisPerintah(ByVal teks As String) As String()
    Dim baris() As String, hasil() As String, i As Long, n As Long, t As String
    baris = Split(Replace(teks, vbCr, ""), vbLf)
    ReDim hasil(0 To UBound(baris))
    For i = LBound(baris) To UBound(baris)
        t = Trim$(baris(i))
        If Len(t) > 0 And Left$(t, 1) <> "#" Then
            hasil(n) = t
            n = n + 1
        End If
    Next i
    If n = 0 Then
        ReDim hasil(0 To -1)
    Else
        ReDim Preserve hasil(0 To n - 1)
    End If
    CoreBarisPerintah = hasil
End Function

' ---------- menjalankan satu perintah patch ----------
Private Sub CoreJalankanSatuPerintah(ByVal baris As String)
    Dim p() As String, cmd As String
    gErrUpdate = ""
    p = Split(baris, "|")
    cmd = UCase$(Trim$(p(0)))
    Select Case cmd
        Case "IMPORT_BAS"
            If UBound(p) < 2 Then
                gErrUpdate = "format IMPORT_BAS salah"
            ElseIf LCase$(Trim$(p(1))) = "modupdate" Or LCase$(Trim$(p(1))) = "modupdatecore" Then
                gErrUpdate = "modul updater tidak boleh diganti lewat patch"
            Else
                CoreGantiKode Trim$(p(1)), CoreAmbil(Trim$(p(2)))
            End If
        Case "SETCODE"
            If UBound(p) < 2 Then
                gErrUpdate = "format SETCODE salah"
            Else
                CoreGantiKode Trim$(p(1)), CoreAmbil(Trim$(p(2)))
            End If
        Case "RUN"
            If UBound(p) < 1 Then
                gErrUpdate = "format RUN salah"
            Else
                CoreRunRutin Trim$(p(1))
            End If
        Case Else
            gErrUpdate = "perintah tidak dikenal: " & cmd
    End Select
End Sub

Private Sub CoreRunRutin(ByVal namaRutin As String)
    On Error GoTo Gagal
    Application.Run "'" & ThisWorkbook.Name & "'!" & namaRutin
    Exit Sub
Gagal:
    gErrUpdate = "RUN " & namaRutin & ": " & Err.Description
End Sub

' Ganti kode modul yang sudah ada (nama tetap). Kalau belum ada, impor dari file.
Private Sub CoreGantiKode(ByVal nama As String, ByVal isi As String)
    Dim comp As Object, cm As Object, n As Long, cadangan As String

    If Len(isi) = 0 Then gErrUpdate = nama & ": sumber kosong. " & gHttpErr: Exit Sub
    If InStr(1, isi, "Attribute VB_Name = """ & nama & """", vbBinaryCompare) = 0 Then
        gErrUpdate = nama & ": nama di file tidak cocok": Exit Sub
    End If

    On Error Resume Next
    Set comp = Nothing
    Set comp = ThisWorkbook.VBProject.VBComponents(nama)
    On Error GoTo 0
    If comp Is Nothing Then
        CoreImportBaru nama, isi
        Exit Sub
    End If

    On Error GoTo GagalGanti
    Set cm = comp.CodeModule
    n = cm.CountOfLines
    If n > 0 Then cadangan = cm.lines(1, n)
    If n > 0 Then cm.DeleteLines 1, n
    cm.AddFromString CoreKodeSaja(isi)
    On Error GoTo 0
    Exit Sub

GagalGanti:
    gErrUpdate = nama & " (ganti kode): " & Err.Description
    On Error Resume Next
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    If Len(cadangan) > 0 Then cm.AddFromString cadangan
    On Error GoTo 0
End Sub

Private Sub CoreImportBaru(ByVal nama As String, ByVal isi As String)
    Dim fso As Object, f As Object, p As String, c As Object
    On Error GoTo Gagal
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = Environ$("TEMP") & "\" & nama & "_" & Format(Now, "yyyymmddhhnnss") & ".bas"
    Set f = fso.CreateTextFile(p, True, False)
    f.Write isi
    f.Close
    Set c = ThisWorkbook.VBProject.VBComponents.Import(p)
    If StrComp(c.Name, nama, vbBinaryCompare) <> 0 Then gErrUpdate = nama & ": hasil impor bernama " & c.Name
    On Error Resume Next
    fso.DeleteFile p
    On Error GoTo 0
    Exit Sub
Gagal:
    gErrUpdate = nama & " (impor): " & Err.Description
End Sub

Private Function CoreKodeSaja(ByVal isi As String) As String
    Dim baris() As String, i As Long, hasil As String
    baris = Split(Replace(isi, vbCr, ""), vbLf)
    For i = LBound(baris) To UBound(baris)
        If LCase$(Left$(Trim$(baris(i)), 10)) <> "attribute " Then hasil = hasil & baris(i) & vbCrLf
    Next i
    CoreKodeSaja = hasil
End Function

' ---------- sesi login (lewat rutin kecil di MHybrid & MAppSecurity) ----------
Private Function CoreSesiUID() As String
    On Error Resume Next
    CoreSesiUID = CStr(Application.Run("'" & ThisWorkbook.Name & "'!SesiGetUID"))
    On Error GoTo 0
End Function

Private Function CoreSesiAktif() As Boolean
    On Error Resume Next
    CoreSesiAktif = CBool(Application.Run("'" & ThisWorkbook.Name & "'!SesiGetSidebar"))
    On Error GoTo 0
End Function

Private Sub CorePulihkanSesi(ByVal uid As String, ByVal aktif As Boolean)
    On Error Resume Next
    Application.Run "'" & ThisWorkbook.Name & "'!SesiSetUID", uid
    Application.Run "'" & ThisWorkbook.Name & "'!SesiSetSidebar", aktif
    Application.Run "'" & ThisWorkbook.Name & "'!PasangEventAplikasi"
    On Error GoTo 0
End Sub

Private Function UpdateMacet() As Boolean
    Dim t As String
    t = GetProp("UpdTick")
    If Len(t) = 0 Then
        UpdateMacet = True
    Else
        UpdateMacet = (CDbl(Now) - CDbl(t) > 2 / 1440)
    End If
End Function
