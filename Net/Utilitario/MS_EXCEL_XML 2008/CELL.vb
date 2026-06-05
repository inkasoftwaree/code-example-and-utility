Option Explicit On 
Option Strict On
Imports System.Text
Public Class CELL
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private DATA_ As DATA
    Private STYLE_ As STYLE
    Private MERGE_ACROSS_ As Integer
    Private FORMULA_ As I_Formula
    Public WriteOnly Property MERGE_ACROSS() As Integer
        Set(ByVal Value As Integer)
            MERGE_ACROSS_ = Value
        End Set
    End Property

    Public WriteOnly Property STYLE() As STYLE
        Set(ByVal Value As STYLE)
            STYLE_ = Value
        End Set
    End Property

    Public WriteOnly Property DATA() As DATA
        Set(ByVal Value As DATA)
            DATA_ = Value
        End Set
    End Property


    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            Dim TX_STYLE_NAME_ As String = ""
            Dim TX_MERGE_ACROSS_ As String = ""
            Dim TX_FORMULA As String = ""
            If STYLE_ Is Nothing Then
                TX_STYLE_NAME_ = "Default"
            Else
                TX_STYLE_NAME_ = STYLE_.NO_STYLE_NAME
            End If
            If MERGE_ACROSS_ > 0 Then
                TX_MERGE_ACROSS_ = "ss:MergeAcross='" & MERGE_ACROSS_ & "'"
            End If
            If Not FORMULA_ Is Nothing Then
                TX_FORMULA = FORMULA_.A_Texto
            End If
            sb.Append("<Cell " & TX_MERGE_ACROSS_ & " ss:StyleID='" & TX_STYLE_NAME_ & "'" & TX_FORMULA & ">" & Microsoft.VisualBasic.vbCrLf)
            If Not DATA_ Is Nothing Then
                sb.Append(DATA_.A_Texto)
            End If
            sb.Append("</Cell>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub

    Public Sub New(Optional ByVal DATA__ As DATA = Nothing, Optional ByVal STYLE__ As STYLE = Nothing, Optional ByVal MERGE_ACROSS__ As Integer = 0, Optional ByVal FORMULA__ As I_Formula = Nothing)
        Constante_ = New CONSTANTE
        DATA_ = DATA__
        STYLE_ = STYLE__
        MERGE_ACROSS_ = MERGE_ACROSS__
        FORMULA_ = FORMULA__
    End Sub
End Class
