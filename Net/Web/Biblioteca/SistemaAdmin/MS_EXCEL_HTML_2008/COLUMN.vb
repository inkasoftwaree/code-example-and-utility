Option Explicit On 
Option Strict On
Imports System.Text
Public Class COLUMN
    Inherits BASE
     Dim sb As StringBuilder
    Protected Friend Function A_Texto() As String
        Try
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub New(Optional ByVal WIDTH__ As Double = 70)

        sb.Append("<col width=" & WIDTH__ & " style='mso-width-source:userset;mso-width-alt:" & WIDTH__ * 36.714285714285715 & ";width=:" & WIDTH__ / 1.320754716981132 & "pt'>")
    End Sub

    Protected Overrides Sub Finalize()
        sb = Nothing
        MyBase.Finalize()
    End Sub
End Class
