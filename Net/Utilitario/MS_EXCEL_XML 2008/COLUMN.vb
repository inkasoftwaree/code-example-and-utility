Option Explicit On 
Option Strict On
Imports System.Text
Public Class COLUMN
    Inherits BASE
    Private Constante_ As CONSTANTE

    'Private STYLE_NAME_ As String
    Private WIDTH_ As Double
    Private COLUMN_STYLE_ As STYLE
    Private HIDDEN_ As Boolean

    Public WriteOnly Property WIDTH() As Double
        Set(ByVal Value As Double)
            WIDTH_ = Value
        End Set
    End Property



    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            'Dim TX_STYLE As String = ""
            'If STYLE_NAME_.Length > 0 Then
            '    TX_STYLE = " ss:StyleID='" & STYLE_NAME_ & "' "
            'End If       
            Dim TX_COLUMN_STYLE As String = " "
            Dim TX_HIDDEN As String = " "
            If Not COLUMN_STYLE_ Is Nothing Then
                TX_COLUMN_STYLE = " ss:StyleID='" & COLUMN_STYLE_.NO_STYLE_NAME & "' "
            End If
            If HIDDEN_ = True Then
                TX_HIDDEN = " ss:Hidden='1' "
            End If
            sb.Append("<Column" & TX_HIDDEN & TX_COLUMN_STYLE & "ss:Width='" & WIDTH_ & "' />")
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(Optional ByVal WIDTH__ As Double = 60.5, Optional ByVal COLUMN_STYLE__ As STYLE = Nothing, Optional ByVal HIDDEN__ As Boolean = False)
        ' STYLE_NAME_ = STYLE_NAME__
        Constante_ = New CONSTANTE
        WIDTH_ = WIDTH__
        COLUMN_STYLE_ = COLUMN_STYLE__
        HIDDEN_ = HIDDEN__
    End Sub


    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub
End Class
