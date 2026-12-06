Attribute VB_Name = "modSimulasiUpdate"
Option Explicit

' Simulasi update 1.0.3: menulis tanda ke property dokumen dan menampilkan pesan.
' Tidak mengubah rumus, sheet, atau data.
Public Sub JalankanSimulasiUpdate()
    Dim p As Object

    On Error Resume Next
    Set p = Nothing
    Set p = ThisWorkbook.CustomDocumentProperties("SimulasiUpdate")
    If p Is Nothing Then
        ThisWorkbook.CustomDocumentProperties.Add Name:="SimulasiUpdate", LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:="1.0.3"
    Else
        p.Value = "1.0.3"
    End If
    On Error GoTo 0

    MsgBox "Simulasi update 1.0.3 berhasil dijalankan. Aplikasi tetap berjalan.", vbInformation
End Sub
