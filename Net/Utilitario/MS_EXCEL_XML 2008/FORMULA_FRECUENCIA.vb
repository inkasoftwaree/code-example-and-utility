Option Explicit On 
Option Strict On
Imports System.Text
Public Class FORMULA_FRECUENCIA
    Inherits BASE
    Implements I_Formula

    Private DATA_RANGE_ As RANGE
    Private GROUP_RANGE_ As RANGE
    Private NUM_ROW_ARRAY_ As Integer

    Public Sub New(ByVal DATA_RANGE__ As RANGE, ByVal GROUP_RANGE__ As RANGE, Optional ByVal NUM_ROW_ARRAY__ As Integer = 0)
        DATA_RANGE_ = DATA_RANGE__
        GROUP_RANGE_ = GROUP_RANGE__
        NUM_ROW_ARRAY_ = NUM_ROW_ARRAY__
    End Sub

    Public Function A_Texto() As String Implements I_Formula.A_Texto
        Dim TX_NUM_ROW_ARRAY As String = " "
        If NUM_ROW_ARRAY_ > 0 Then
            TX_NUM_ROW_ARRAY = " ss:ArrayRange='RC:R[" & NUM_ROW_ARRAY_ & "]C' "
        End If
        Return TX_NUM_ROW_ARRAY & " ss:Formula='=FREQUENCY(" & DATA_RANGE_.A_Texto & "," & GROUP_RANGE_.A_Texto & ")' "
    End Function
End Class