Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class DATA
    Inherits BASE
    Private TX_DATA_ As String
    Private Constante_ As CONSTANTE
    Private TIPO_DATO_ As E_DATA_TYPE
    Private BOLD_ As Boolean
    Private ITALIC_ As Boolean
    Private UNDERLINE_ As Boolean
    Private FONT_COLOR_ As String

    Public WriteOnly Property TX_DATA() As String
        Set(ByVal Value As String)
            TX_DATA_ = Value
        End Set
    End Property


    Protected Friend Function A_Texto() As String
        Try
            If TX_DATA_ Is System.DBNull.Value Then TX_DATA_ = ""
            If TX_DATA_ Is Nothing Then TX_DATA_ = ""
            If TX_DATA_.Length = 0 Then TX_DATA_ = ""
            Dim sb As New StringBuilder
            Dim I As Integer = 0
            Dim TX_STYLE_CUSTOM As String = " "
            'If TX_DATA_.Trim = "MAMERTO" Then
            '    Dim O As String = ""
            'End If
            If BOLD_ = True Or ITALIC_ = True Or UNDERLINE_ = True Or FONT_COLOR_.Length > 0 Then
                TX_STYLE_CUSTOM = " xmlns='http://www.w3.org/TR/REC-html40' "
                If BOLD_ = True Then
                    TX_DATA_ = "<B>" & TX_DATA_ & "</B>"
                End If
                If ITALIC_ = True Then
                    TX_DATA_ = "<I>" & TX_DATA_ & "</I>"
                End If
                If UNDERLINE_ = True Then
                    TX_DATA_ = "<U>" & TX_DATA_ & "</U>"
                End If
                If FONT_COLOR_.Length > 0 Then
                    TX_DATA_ = "<Font html:Color='" & FONT_COLOR_ & "'>" & TX_DATA_ & "</Font>"
                End If
                sb.Append("<ss:Data ss:Type='String'" & TX_STYLE_CUSTOM & ">" & TX_DATA_ & "</ss:Data>" & Microsoft.VisualBasic.vbCrLf)
            Else
                sb.Append("<Data ss:Type='" & Constante_.Tipo_Objeto(TIPO_DATO_) & "' >" & TX_DATA_ & "</Data>" & Microsoft.VisualBasic.vbCrLf)
            End If



            'sb.Append("<NamedCell ss:Name='Print_Area'/>" & Microsoft.VisualBasic.vbCrLf)

            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public Sub New(ByVal TX_DATA__ As String, Optional ByVal TIPO_DATO__ As E_DATA_TYPE = E_DATA_TYPE.STRING_, Optional ByVal FONT_COLOR__ As String = "")
        Constante_ = New CONSTANTE
        TIPO_DATO_ = TIPO_DATO__
        TX_DATA_ = TX_DATA__
        FONT_COLOR_ = FONT_COLOR__
    End Sub



End Class