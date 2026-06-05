Option Explicit On 
Option Strict On
Imports System.Text
Public Class TABLE_ROW
    Inherits BASE
    Private CELDAS_() As TABLE_CELL = New TABLE_CELL() {}
    Private QT_ALTO_ As Integer

    Public Function ADD_CELL(ByVal CELDAS__ As TABLE_CELL) As TABLE_CELL
        Try
            ReDim Preserve CELDAS_(CELDAS_.Length)
            CELDAS_(CELDAS_.Length - 1) = CELDAS__
            Return CELDAS_(CELDAS_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function DAME_FILA() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<w:tr>" & Microsoft.VisualBasic.vbCrLf)
            If QT_ALTO_ > 0 Then
                sb.Append("<w:trPr>")
                sb.Append(TX_LARGO)
                sb.Append("</w:trPr>" & Microsoft.VisualBasic.vbCrLf)
            End If

            Dim c As TABLE_CELL
            For Each c In CELDAS_
                sb.Append(c.A_Texto)
                c.Dispose()
                c = Nothing
            Next c

            sb.Append("</w:tr>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public WriteOnly Property QT_ALTO() As Integer
        Set(ByVal Value As Integer)
            QT_ALTO_ = Value
        End Set
    End Property

    Public ReadOnly Property TX_LARGO() As String
        Get
            If QT_ALTO_ > 0 Then
                Return "<w:trHeight w:val='" & QT_ALTO_ & "'/>"
            Else
                Return ""
            End If
        End Get
    End Property

    Public Sub New(ByVal CELDA__() As TABLE_CELL)
        CELDAS_ = CELDA__
    End Sub
    Public Sub New()

    End Sub
End Class
