Option Explicit On 
Option Strict On
Imports System.Text
Public Class TABLE
    Inherits BASE

    Private COLUMN_() As COLUMN = New COLUMN() {}

    Private ROW_() As ROW = New ROW() {}

    Private QT_SALTOS_ As Integer
    Private QT_ANCHO_ As Integer
    Private SALTO_ As E_TYPE_JUMPS = E_TYPE_JUMPS.NONE
    Private Constante_ As CONSTANTE
    Private QT_TAB_INDENTADO_ As Integer
    Private ALINEACION_ As E_HORIZONTAL_ALIGNMENT = E_HORIZONTAL_ALIGNMENT.NONE

    Public Function ADD_COLUMN(ByVal COLUMN__ As COLUMN) As COLUMN
        Try
            ReDim Preserve COLUMN_(COLUMN_.Length)
            COLUMN_(COLUMN_.Length - 1) = COLUMN__
            Return COLUMN_(COLUMN_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

  


    Public Function ADD_ROW(ByVal ROW__ As ROW) As ROW
        Try
            ReDim Preserve ROW_(ROW_.Length)
            ROW_(ROW_.Length - 1) = ROW__
            Return ROW_(ROW_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Function ADD_ROW() As ROW
        Try
            ReDim Preserve ROW_(ROW_.Length)
            ROW_(ROW_.Length - 1) = New ROW
            Return ROW_(ROW_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Sub New()
        Constante_ = New CONSTANTE
    End Sub

    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<Table  x:FullColumns='1' x:FullRows='1' >" & Microsoft.VisualBasic.vbCrLf)

            'sb.Append(" <Column ss:AutoFitWidth='0' />" & Microsoft.VisualBasic.vbCrLf)

            Dim c As COLUMN
            For Each c In COLUMN_
                sb.Append(c.A_Texto)
            Next c

            Dim r As ROW
            For Each r In ROW_
                sb.Append(r.A_Texto)
            Next r

            sb.Append("</Table>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
