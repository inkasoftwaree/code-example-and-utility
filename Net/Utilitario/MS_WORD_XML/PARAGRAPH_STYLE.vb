Option Explicit On 
Option Strict On
Imports System.Text
Public Class PARAGRAPH_STYLE
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private ALINEACION_ As E_HORIZONTAL_ALIGNMENT
    Private TAB_ As TAB
    'Private QT_TAB_ As Integer
    'Private TIPO_TAB_ As E_TAB_TYPE
    'Private QT_TABULACIONES_COORDINADAS_ As Integer
    'Public WriteOnly Property QT_TABULACIONES_COORDINADAS() As Integer
    '    Set(ByVal Value As Integer)
    '        QT_TABULACIONES_COORDINADAS_ = Value
    '    End Set
    'End Property

    Public WriteOnly Property ALINEACION() As E_HORIZONTAL_ALIGNMENT
        Set(ByVal Value As E_HORIZONTAL_ALIGNMENT)
            ALINEACION_ = Value
        End Set
    End Property

    Private ReadOnly Property TX_ALINEACION_HORIZONTAL() As String
        Get
            If ALINEACION_ <> E_HORIZONTAL_ALIGNMENT.NONE Then
                Return "<w:jc w:val='" & Constante_.Alineacion_Horizontal(ALINEACION_) & "' />"
            Else
                Return ""
            End If

        End Get
    End Property

    Protected Friend Function A_Texto() As String
        Dim sb As New StringBuilder("")
        Dim i As Integer = 0
        Try


            sb.Append("<w:pPr>" & Microsoft.VisualBasic.vbCrLf)

            If Not TAB_ Is Nothing Then
                sb.Append(TAB_.A_Texto("PARAGRAPH"))
            End If
            'If QT_TABULACIONES_COORDINADAS_ > 0 Then
            '    sb.Append("<w:tabs>")
            '    For i = 0 To QT_TABULACIONES_COORDINADAS_ - 1
            '        sb.Append("<w:tab w:pos='" & Constante_.QT_ANCHO_COLUMNA_TAB_TWIP * (i + 1) & "'/>")
            '    Next
            '    sb.Append("</w:tabs>")
            'End If




            'If TIPO_TAB_ = E_TAB_TYPE.NOT_FISRT_LINE_TABULATION Then
            '    sb.Append("<w:ind w:left='" & QT_TAB_ * Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "' w:hanging='" & QT_TAB_ * Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "'/>")
            '    'sb.Append("<w:ind w:left='3000' w:hanging='3000'/>")
            'ElseIf TIPO_TAB_ = E_TAB_TYPE.TABULATION_ANY_PARAGRAPHS Then
            '    sb.Append("<w:ind w:left='" & QT_TAB_ * Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "' />")
            '    'sb.Append("<w:ind w:left='1500' />")
            'End If

            sb.Append(TX_ALINEACION_HORIZONTAL & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<w:pStyle w:val='ParrafoPredeterminado'/>")

            sb.Append("</w:pPr>" & Microsoft.VisualBasic.vbCrLf)

            Return sb.ToString

        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(Optional ByVal ALINEACION__ As E_HORIZONTAL_ALIGNMENT = E_HORIZONTAL_ALIGNMENT.LEFT, _
                   Optional ByVal TAB__ As TAB = Nothing)
        ALINEACION_ = ALINEACION__
        TAB_ = TAB__
        Constante_ = New CONSTANTE
    End Sub
    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub
End Class


