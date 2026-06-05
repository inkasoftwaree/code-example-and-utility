Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class WORD
    Inherits BASE
    Private TX_WORD_ As String
    Private Constante_ As CONSTANTE
    Private QT_BREAK_LINE_ As Integer
    Private FONT_ As FONT
    Private TAB_ As TAB

    Public WriteOnly Property FONT() As FONT
        Set(ByVal Value As FONT)
            FONT_ = Value
        End Set
    End Property

    Public WriteOnly Property BREAK_LINE() As Integer
        Set(ByVal Value As Integer)
            QT_BREAK_LINE_ = Value
        End Set
    End Property

    Public WriteOnly Property TX_WORD() As String
        Set(ByVal Value As String)
            TX_WORD_ = Value
        End Set
    End Property

    'Public WriteOnly Property QT_TAB() As Integer
    '    Set(ByVal Value As Integer)
    '        QT_TAB_ = Value
    '    End Set
    'End Property

    'Private Function NU_TAMANO_TWIPS_TAB(ByVal NU_CARACTERES As Integer) As Integer
    '    Dim NU_TAMANO_CARACTER_TWIPS As Integer = QT_TAMANO_LETRA_ * 20
    '    Dim NU_TAMANO_TAB_PALABRA As Integer = NU_TAMANO_CARACTER_TWIPS * NU_CARACTERES
    '    Return NU_TAMANO_TAB_PALABRA
    'End Function

    Protected Friend Function A_Texto() As String
        Try
            If TX_WORD_ Is Nothing Then Return ""
            If TX_WORD_.Length = 0 Then Return ""
            Dim sb As New StringBuilder
            Dim I As Integer = 0

            sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)

            If Not FONT_ Is Nothing Then
                sb.Append(FONT_.A_Texto)
            End If

            If Not TAB_ Is Nothing Then
                sb.Append(TAB_.A_Texto & Microsoft.VisualBasic.vbCrLf)
            End If

            'If Me.QT_TAB_ > 0 Then
            '    'sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)
            '    For I = 0 To QT_TAB_ - 1
            '        'sb.Append("<w:tab w:left='" & Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "' />" & Microsoft.VisualBasic.vbCrLf)
            '        sb.Append("<w:tab />" & Microsoft.VisualBasic.vbCrLf)
            '    Next
            '    'sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
            'End If

            sb.Append("<w:t>" & TX_WORD_ & "</w:t>" & Microsoft.VisualBasic.vbCrLf)

            If QT_BREAK_LINE_ > 0 Then
                For I = 0 To QT_BREAK_LINE_ - 1
                    'sb.Append("<w:cr />")
                    sb.Append("<w:br/>")
                Next
            End If

            'If TYPE_JUMPS_ = E_TYPE_JUMPS.PAGE Then
            '    sb.Append("<w:br w:type='page'/>")
            'End If

            sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)

            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public Sub New(ByVal TX_WORD__ As String)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
    End Sub

    'Public Sub New(Optional ByVal TX_WORD__ As String = "", Optional ByVal FONT__ As FONT = Nothing, Optional ByVal QT_TAB__ As Integer = 0, Optional ByVal S As Integer = 0)

    '    Constante_ = New CONSTANTE
    '    TX_WORD_ = TX_WORD__
    '    QT_TAB_ = QT_TAB__
    '    FONT_ = FONT__

    'End Sub
    Public Sub New(ByVal TX_WORD__ As String, ByVal FONT__ As FONT, ByVal TAB__ As TAB, ByVal QT_BREAK_LINE__ As Integer)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        TAB_ = TAB__
        QT_BREAK_LINE_ = QT_BREAK_LINE__
        FONT_ = FONT__
    End Sub
    Public Sub New(ByVal TX_WORD__ As String, ByVal TAB__ As TAB, ByVal QT_BREAK_LINE__ As Integer)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        TAB_ = TAB__
        QT_BREAK_LINE_ = QT_BREAK_LINE__
    End Sub

    Public Sub New(ByVal TX_WORD__ As String, ByVal FONT__ As FONT, ByVal TAB__ As TAB)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        TAB_ = TAB__
        FONT_ = FONT__
    End Sub

    Public Sub New(ByVal TX_WORD__ As String, ByVal FONT__ As FONT)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        FONT_ = FONT__
    End Sub
    Public Sub New(ByVal TX_WORD__ As String, ByVal QT_BREAK_LINE__ As Integer)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        QT_BREAK_LINE_ = QT_BREAK_LINE__
    End Sub

    Public Sub New(ByVal TX_WORD__ As String, ByVal TAB__ As TAB)
        Constante_ = New CONSTANTE
        TX_WORD_ = TX_WORD__
        TAB_ = TAB__
    End Sub

End Class