Attribute VB_Name = "BasInicio"
Option Explicit






Public Sub BorrarTemp()
    On Error Resume Next
    Kill (App.Path & "\*.TMP") 'borra ARCHIVOS TEMPORALES
    On Error GoTo 0
End Sub

