Attribute VB_Name = "modUpdateCore"
Option Explicit

' ==========================================================================
' modUpdateCore - logika update. Boleh diganti lewat GitHub kapan saja.
' Patch dijalankan BERURUTAN sesuai daftar_versi.txt (tidak ada lompatan).
' ==========================================================================
Private Const CORE_URL_DAFTAR As String = "https://raw.githubusercontent.com/yankcellular-dev/SPJ-BOS-YC-ENGINE/main/daftar_versi.txt"
Private Const CORE_URL_PATCH As String = "https://raw.githubusercontent.com/yankcellular-dev/SPJ-BOS-YC-ENGINE/main/patch_"
Private Const CORE_FOLDER_UJI As String = "D:\Claude Ai\uji_update\"
Public gErrUpdate As String

Public Sub JalankanUpdateCore()
    Dim vLokal As String, daftar As Variant, vTarget As String
    Dim i As Long, idxLokal As Long, teksPatch As String, vBerikut As String
    Dim sesiUID As String, sesiAktif As Boolean, evAsal As Boolean
    Dim ada As Boolean

    evAsal = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo Gagal

    vLokal = CoreBacaVersi()
    daftar = CoreBacaDaftar()
    If Not IsArray(daftar) Then
        MsgBox "Tidak bisa mengambil daftar versi. Pastikan internet tersambung.", vbExclamation
        GoTo Selesai
    End If

    ' Cari posisi versi lokal dalam daftar
    idxLokal = -1
    For i = LBound(daftar) To UBound(daftar)
        If daftar(i) = vLokal Then idxLokal = i
    Next i
    If idxLokal = -1 Then
        MsgBox "Versi lokal " & vLokal & " tidak ada di daftar_versi.txt. Update dibatalkan.", vbCritical
        GoTo Selesai
    End If

    If idxLokal = UBound(daftar) Then
        MsgBox "Aplikasi sudah versi terbaru (" & vLokal & ").", vbInformation
        GoTo Selesai
    End If

    vTarget = daftar(UBound(daftar))
    If MsgBox("Tersedia update dari " & vLokal & " ke " & vTarget & "." & vbCrLf & _
              "File dicadangkan dulu. Lanjutkan?", vbYesNo + vbQuestion) <> vbYes Then GoTo Selesai

    ThisWorkbook.SaveCopyAs ThisWorkbook.Path & "\cadangan_" & vLokal & "_" & _
                            Format(Now, "yyyymmdd_hhnnss") & ".xlsm"

    ' Simpan sesi login sebelum modul diganti
    sesiUID = CoreSesiUID()
    sesiAktif = CoreSesiAktif()

    ' Jalankan patch berurutan: versi setelah lokal s.d. target
    For i = idxLokal + 1 To UBound(daftar)
        vBerikut = daftar(i)
        teksPatch = CoreAmbil(CoreSumberPatch(vBerikut))
        If Len(teksPatch) = 0 Then
            MsgBox "Patch " & vBerikut & " gagal diunduh. Berhenti di versi " & vLokal & ".", vbCritical
            GoTo SelesaiSesi
        End If
        If Not CoreJalankanPatch(teksPatch) Then
            MsgBox "Patch " & vBerikut & " belum lengkap. Berhenti di versi " & vLokal & "." & vbCrLf & _
                   "Penyebab: " & gErrUpdate, vbExclamation
            GoTo SelesaiSesi
        End If
        CoreTulisVersi vBerikut
        vLokal = vBerikut
    Next i

    MsgBox "Update selesai sampai versi " & vLokal & IIf(CoreAdaFile("versi.txt"), " (mode uji lokal)", "") & _
           ". Aplikasi tetap berjalan, tidak perlu ditutup.", vbInformation

SelesaiSesi:
    CorePulihkanSesi sesiUID, sesiAktif
Selesai:
    Application.EnableEvents = evAsal
    Exit Sub

Gagal:
    MsgBox "Update gagal: " & Err.Description & " (" & Err.Number & ")", vbCritical
    Resume Selesai
End Sub

' ---------- versi ----------
Private Function CoreBacaVersi() As String
    Dim p As Object
    On Error Resume Next
    Set p = ThisWorkbook.CustomDocumentProperties("VersiAplikasi")
    If Not p Is Nothing Then CoreBacaVersi = CStr(p.Value)
    If Len(CoreBacaVersi) = 0 Then CoreBacaVersi = CStr(ThisWorkbook.Worksheets("ttg").Range("ZZ1").Value)
    On Error GoTo 0
End Function

Private Sub CoreTulisVersi(ByVal v As String)
    Dim p As Object, ws As Worksheet, wasProt As Boolean
    On Error Resume Next
    Set p = Nothing
    Set p = ThisWorkbook.CustomDocumentProperties("VersiAplikasi")
    If p Is Nothing Then
        ThisWorkbook.CustomDocumentProperties.Add Name:="VersiAplikasi", LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:=v
    Else
        p.Value = v
    End If
    Err.Clear

    Set ws = ThisWorkbook.Worksheets("ttg")
    wasProt = ws.ProtectContents
    If wasProt Then Application.Run "'" & ThisWorkbook.Name & "'!BukaSheetAman", ws
    ws.Range("ZZ1").Value = v
    If wasProt Then Application.Run "'" & ThisWorkbook.Name & "'!KunciSheetAman", ws
    On Error GoTo 0
End Sub

' ---------- sumber (folder uji atau GitHub) ----------
Private Function CoreAdaFile(ByVal nama As String) As Boolean
    On Error Resume Next
    CoreAdaFile = (Dir(CORE_FOLDER_UJI & nama) <> "")
    On Error GoTo 0
End Function

' Daftar versi: array string berurutan, atau Empty kalau gagal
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
    Dim f As Integer, isi As String, x As Object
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
        On Error Resume Next
        Close #f
        On Error GoTo 0
        CoreAmbil = ""
        Exit Function
    End If
    On Error GoTo GagalHttp
    Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    x.Open "GET", sumber & "?t=" & Format(Now, "hhnnss"), False
    x.Send
    If x.Status = 200 Then CoreAmbil = x.responseText
    Exit Function
GagalHttp:
    CoreAmbil = ""
End Function

' ---------- menjalankan satu patch ----------
Private Function CoreJalankanPatch(ByVal teks As String) As Boolean
    Dim baris As Variant, p() As String, cmd As String, ok As Boolean
    ok = True
    gErrUpdate = ""
    For Each baris In Split(Replace(teks, vbCr, ""), vbLf)
        If Len(Trim$(baris)) > 0 And Left$(Trim$(baris), 1) <> "#" Then
            p = Split(Trim$(baris), "|")
            cmd = UCase$(Trim$(p(0)))
            Select Case cmd
                Case "IMPORT_BAS"
                    If UBound(p) < 2 Then
                        gErrUpdate = "format IMPORT_BAS salah": ok = False
                    ElseIf LCase$(Trim$(p(1))) = "modupdate" Or LCase$(Trim$(p(1))) = "modupdatecore" Then
                        gErrUpdate = "modul updater tidak boleh diganti lewat patch": ok = False
                    Else
                        If Not CoreGantiKode(Trim$(p(1)), CoreAmbil(Trim$(p(2)))) Then ok = False
                    End If
                Case "SETCODE"
                    If UBound(p) < 2 Then
                        gErrUpdate = "format SETCODE salah": ok = False
                    ElseIf Not CoreGantiKode(Trim$(p(1)), CoreAmbil(Trim$(p(2)))) Then
                        ok = False
                    End If
                Case "RUN"
                    If UBound(p) < 1 Then
                        gErrUpdate = "format RUN salah": ok = False
                    ElseIf Not CoreRunRutin(Trim$(p(1))) Then
                        ok = False
                    End If
                Case Else
                    gErrUpdate = "perintah tidak dikenal: " & cmd
                    ok = False
            End Select
        End If
        If Not ok Then Exit For
    Next baris
    CoreJalankanPatch = ok
End Function

Private Function CoreRunRutin(ByVal namaRutin As String) As Boolean
    On Error GoTo Gagal
    Application.Run "'" & ThisWorkbook.Name & "'!" & namaRutin
    CoreRunRutin = True
    Exit Function
Gagal:
    gErrUpdate = "RUN " & namaRutin & ": " & Err.Description
    CoreRunRutin = False
End Function

' Ganti kode modul/sheet yang sudah ada (nama tetap). Kalau belum ada, impor dari file.
Private Function CoreGantiKode(ByVal nama As String, ByVal isi As String) As Boolean
    Dim comp As Object, cm As Object, n As Long, cadangan As String

    CoreGantiKode = False
    If Len(isi) = 0 Then gErrUpdate = nama & ": sumber kosong atau tidak bisa dibuka": Exit Function
    If InStr(1, isi, "Attribute VB_Name = """ & nama & """", vbBinaryCompare) = 0 Then
        gErrUpdate = nama & ": nama di file tidak cocok": Exit Function
    End If

    On Error Resume Next
    Set comp = Nothing
    Set comp = ThisWorkbook.VBProject.VBComponents(nama)
    On Error GoTo 0
    If comp Is Nothing Then
        CoreGantiKode = CoreImportBaru(nama, isi)
        Exit Function
    End If

    On Error GoTo GagalGanti
    Set cm = comp.CodeModule
    n = cm.CountOfLines
    If n > 0 Then cadangan = cm.Lines(1, n)
    If n > 0 Then cm.DeleteLines 1, n
    cm.AddFromString CoreKodeSaja(isi)
    On Error GoTo 0
    CoreGantiKode = True
    Exit Function

GagalGanti:
    gErrUpdate = nama & " (ganti kode): " & Err.Description
    On Error Resume Next
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    If Len(cadangan) > 0 Then cm.AddFromString cadangan
    On Error GoTo 0
End Function

Private Function CoreImportBaru(ByVal nama As String, ByVal isi As String) As Boolean
    Dim fso As Object, f As Object, p As String, c As Object
    On Error GoTo Gagal
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = Environ$("TEMP") & "\" & nama & "_" & Format(Now, "yyyymmddhhnnss") & ".bas"
    Set f = fso.CreateTextFile(p, True, False)
    f.Write isi
    f.Close
    Set c = ThisWorkbook.VBProject.VBComponents.Import(p)
    If StrComp(c.Name, nama, vbBinaryCompare) <> 0 Then
        gErrUpdate = nama & ": hasil impor bernama " & c.Name
        CoreImportBaru = False
    Else
        CoreImportBaru = True
    End If
    On Error Resume Next
    fso.DeleteFile p
    On Error GoTo 0
    Exit Function
Gagal:
    gErrUpdate = nama & " (impor): " & Err.Description
    CoreImportBaru = False
End Function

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
