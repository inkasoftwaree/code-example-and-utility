Option Explicit On 
Option Strict On
Imports System.Text
Public Class ROW
    Inherits BASE
    Private CELL_() As CELL = New CELL() {}
    Private QT_ALTO_ As Integer

    Public Function ADD_CELL(ByVal CELL__ As CELL) As CELL
        Try
            ReDim Preserve CELL_(CELL_.Length)
            CELL_(CELL_.Length - 1) = CELL__
            Return CELL_(CELL_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<Row " & TX_LARGO & " >" & Microsoft.VisualBasic.vbCrLf)
         

            Dim c As CELL
            For Each c In CELL_
                sb.Append(c.A_Texto)
                c.Dispose()
                c = Nothing
            Next c

            sb.Append("</Row>" & Microsoft.VisualBasic.vbCrLf)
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
                Return " ss:Height='" & QT_ALTO_ & "' "
            Else
                Return ""
            End If
        End Get
    End Property


    'Public Sub New(ByVal CELL__() As CELL)
    '    CELL_ = CELL__
    'End Sub
    Public Sub New(ByVal CELL__ As CELL)
        ReDim Preserve CELL_(CELL_.Length)
        CELL_(CELL_.Length - 1) = CELL__
    End Sub

    Public Sub New(ByVal ParamArray CELL__() As CELL)
        Dim C As CELL
        For Each C In CELL__
            ReDim Preserve CELL_(CELL_.Length)
            CELL_(CELL_.Length - 1) = C
        Next
    End Sub

    Public Sub New()

    End Sub
End Class
