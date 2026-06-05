Option Explicit On 
Option Strict On
Imports System.Text
Public Class COLOR
    Inherits BASE
    Private RED_ As Integer
    Private GREEN_ As Integer
    Private BLUE_ As Integer
    Protected Friend Function A_Texto() As String
        Try
            Return "#" & Microsoft.VisualBasic.Hex(RED_) & Microsoft.VisualBasic.Hex(GREEN_) & Microsoft.VisualBasic.Hex(BLUE_)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub

    Public Sub New(ByVal RED__ As Integer, ByVal GREEN__ As Integer, ByVal BLUE__ As Integer)
        RED_ = RED__
        GREEN_ = GREEN__
        BLUE_ = BLUE__
    End Sub
End Class
