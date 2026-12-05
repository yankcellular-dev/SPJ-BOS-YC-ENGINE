Attribute VB_Name = "modSimulasiUpdate"
Option Explicit

' Simulasi update: hanya menulis tanda ke property dokumen dan menampilkan pesan.
' Tidak mengubah rumus, sheet, atau data.
Public Sub JalankanSimulasiUpdate()
    Dim p As Object

    On Error Resume Next
    Set p = Nothing
    Set p = ThisWorkbook.CustomDocumentProperties("SimulasiUpdate")
    If p Is Nothing Then
        ThisWorkbook.CustomDocumentProperties.Add Name:="SimulasiUpdate", LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:="terpasang"
    Else
        p.Value = "terpasang"
    End If
    On Error GoTo 0

    MsgBox "Simulasi update berhasil dijalankan. Aplikasi tetap berjalan.", vbInformation
End Sub
