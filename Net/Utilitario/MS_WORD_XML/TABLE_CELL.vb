Option Explicit On 
Option Strict On
Imports System.Text
Public Class TABLE_CELL
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private PARRAFO_ As PARAGRAPH
    Private ESTILO_CELDA_ As CELL_STYLE

    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<w:tc>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append(ESTILO_CELDA_.A_Texto)
            'If BORDE_.FL_BORDE = True Or QT_ANCHO_ > 0 Or QT_COLUMNAS_UNIDAS_ > 0 Or FL_FILAS_UNIDAS_ = True Or ALINEACION_VERTICAL_ <> E_ALINEACION_VERTICAL.none Then
            '    sb.Append("<w:tcPr>" & Microsoft.VisualBasic.vbCrLf)
            '    sb.Append(TX_ANCHO)
            '    sb.Append(TX_ALINEACION_VERTICAL)
            '    sb.Append(TX_FILAS_UNIDAS)
            '    sb.Append(TX_COLUMNAS_UNIDAS)
            '    sb.Append(BORDE_.DAME_BORDE)
            '    sb.Append("</w:tcPr>" & Microsoft.VisualBasic.vbCrLf)
            'End If
            sb.Append(PARRAFO_.A_Texto)
            sb.Append("</w:tc>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(ByVal PARRAFO__ As PARAGRAPH, Optional ByVal ESTILO_CELDA__ As CELL_STYLE = Nothing)
        Constante_ = New CONSTANTE
        PARRAFO_ = PARRAFO__
        If ESTILO_CELDA__ Is Nothing Then
            ESTILO_CELDA_ = New CELL_STYLE
        Else
            ESTILO_CELDA_ = ESTILO_CELDA__
        End If
    End Sub

    Public WriteOnly Property CELL_STYLE() As CELL_STYLE
        Set(ByVal Value As CELL_STYLE)
            ESTILO_CELDA_ = Value
        End Set
    End Property

    Public WriteOnly Property PARAGRAPH() As PARAGRAPH
        Set(ByVal Value As PARAGRAPH)
            PARRAFO_ = Value
        End Set
    End Property

    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub
End Class
