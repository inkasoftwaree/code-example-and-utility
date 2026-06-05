Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class FORMAT_CONDITIONAL
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private VALUE_1_ As String
    Private VALUE_2_ As String
    Private FORMATO_STRING_ As String
    Private CONDICION_ As E_TYPE_CONDITION
    Private RANGE_ As RANGE


    Public WriteOnly Property VALUE_1() As String
        Set(ByVal Value As String)
            VALUE_1_ = Value
        End Set
    End Property

    Public WriteOnly Property VALUE_2() As String
        Set(ByVal Value As String)
            VALUE_2_ = Value
        End Set
    End Property

    Public WriteOnly Property FORMATO_STRING() As String
        Set(ByVal Value As String)
            FORMATO_STRING_ = Value
        End Set
    End Property

    Public WriteOnly Property CONDICION() As E_TYPE_CONDITION
        Set(ByVal Value As E_TYPE_CONDITION)
            CONDICION_ = Value
        End Set
    End Property

    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<ConditionalFormatting xmlns='urn:schemas-microsoft-com:office:excel'>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Range>" & RANGE_.A_Texto & "</Range>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Condition>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Qualifier>" & Constante_.Tipo_Condicion_Formato(CONDICION_) & "</Qualifier>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("<Value1>" & VALUE_1_ & "</Value1>" & Microsoft.VisualBasic.vbCrLf)
            If VALUE_2_.Trim.Length > 0 Then
                sb.Append("<Value2>" & VALUE_2_ & "</Value2>" & Microsoft.VisualBasic.vbCrLf)
            End If

            sb.Append("<Format Style='" & FORMATO_STRING_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</Condition>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append("</ConditionalFormatting>" & Microsoft.VisualBasic.vbCrLf)

            'Style='color:#FFFFCC'

            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public Sub New(ByVal CONDICION__ As E_TYPE_CONDITION, _
                   ByVal VALUE_1__ As String, _
                   ByVal VALUE_2__ As String, _
                   ByVal FORMATO_STRING__ As String, ByVal RANGE__ As RANGE)

        Constante_ = New CONSTANTE
        CONDICION_ = CONDICION__
        VALUE_1_ = VALUE_1__
        VALUE_2_ = VALUE_2__
        FORMATO_STRING_ = FORMATO_STRING__
        RANGE_ = RANGE__
    End Sub



End Class