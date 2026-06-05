Option Explicit On 
Option Strict On
Imports System.Text
Public Class STYLE
    Inherits BASE
    Dim sb As StringBuilder
    Protected Friend Function A_Texto() As String
        Try
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(ByVal NOMBRE_ESTILO__ As String, ByVal ESTILOS__ As String)
        sb = New StringBuilder
        sb.Append("." & NOMBRE_ESTILO__)
        'sb.Append("{mso-style-parent:cssgeneral;")
        sb.Append("{mso-style-parent:cssgeneral;")
        sb.Append(ESTILOS__)
        sb.Append("}")
    End Sub
    Protected Overloads Sub Dispose(ByVal disposing As Boolean)
        sb = Nothing
        MyBase.Finalize()
    End Sub
End Class