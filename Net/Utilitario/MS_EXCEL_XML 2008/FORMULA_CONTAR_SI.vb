Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class FORMULA_CONTAR_SI
    Inherits BASE
    Implements I_Formula


    Private Constante_ As CONSTANTE
    Private CRITERIA_ As String
    Private RANGE_ As RANGE
 
    Public Sub New(ByVal RANGE__ As RANGE, _
                   ByVal CRITERIA__ As String)
        RANGE_ = RANGE__
        CRITERIA_ = CRITERIA__
    End Sub

    Protected Friend Function A_Texto() As String Implements I_Formula.A_Texto
        Return " ss:Formula='=COUNTIF(" & RANGE_.A_Texto & "," & CRITERIA_ & ")' "
    End Function
End Class