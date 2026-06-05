Option Strict On
Option Explicit On 
Public Class TAB
    Private QT_NUMBER_TABULATIONS_ As Integer
    Private TAB_TYPE_ As E_TAB_TYPE
    Private QT_WIDTH_TABULATION_TWIP_ As Integer
    Private QT_COLUMNS_NUMBERS_TABS_ As Integer
    Private Constante_ As CONSTANTE
    Public WriteOnly Property QT_COLUMNS_NUMBERS_TABS() As Integer
        Set(ByVal Value As Integer)
            QT_COLUMNS_NUMBERS_TABS_ = Value
        End Set
    End Property
    Public WriteOnly Property QT_WIDTH_TABULATION_TWIP() As Integer
        Set(ByVal Value As Integer)
            QT_WIDTH_TABULATION_TWIP_ = Value
        End Set
    End Property
    Public WriteOnly Property TAB_TYPE() As E_TAB_TYPE
        Set(ByVal Value As E_TAB_TYPE)
            TAB_TYPE_ = Value
        End Set
    End Property


    Public Function A_Texto(Optional ByVal Parent__ As String = "WORD") As String
        Dim sb As New System.Text.StringBuilder("")
        Dim I As Integer = 0
        If QT_WIDTH_TABULATION_TWIP_ = 0 Then
            QT_WIDTH_TABULATION_TWIP_ = Constante_.QT_ANCHO_COLUMNA_TAB_TWIP
        End If
        If Parent__ = "PARAGRAPH" Then
            If QT_COLUMNS_NUMBERS_TABS_ > 0 Then
                sb.Append("<w:tabs>")
                For I = 0 To QT_COLUMNS_NUMBERS_TABS_ - 1
                    sb.Append("<w:tab w:pos='" & QT_WIDTH_TABULATION_TWIP_ * (I + 1) & "'/>")
                Next
                sb.Append("</w:tabs>")
            End If

            If TAB_TYPE_ = E_TAB_TYPE.NOT_FISRT_LINE_TABULATION Then
                sb.Append("<w:ind w:left='" & QT_NUMBER_TABULATIONS_ * QT_WIDTH_TABULATION_TWIP_ & "' w:hanging='" & QT_NUMBER_TABULATIONS_ * QT_WIDTH_TABULATION_TWIP_ & "'/>")
            ElseIf TAB_TYPE_ = E_TAB_TYPE.TABULATION_ANY_PARAGRAPHS Then
                sb.Append("<w:ind w:left='" & QT_NUMBER_TABULATIONS_ * QT_WIDTH_TABULATION_TWIP_ & "' />")
            End If
        Else
            For I = 0 To QT_NUMBER_TABULATIONS_ - 1
                sb.Append("<w:tab />" & Microsoft.VisualBasic.vbCrLf)
            Next
        End If

        Return sb.ToString
    End Function

    Public Sub New(Optional ByVal QT_NUMBER_TABULATIONS__ As Integer = 1)
        Constante_ = New CONSTANTE
        QT_NUMBER_TABULATIONS_ = QT_NUMBER_TABULATIONS__
    End Sub
    Public Sub New(ByVal TAB_TYPE__ As E_TAB_TYPE)
        Constante_ = New CONSTANTE
        TAB_TYPE_ = TAB_TYPE__
        QT_NUMBER_TABULATIONS_ = 1
        QT_WIDTH_TABULATION_TWIP_ = 0
        QT_COLUMNS_NUMBERS_TABS_ = 1
    End Sub
End Class
