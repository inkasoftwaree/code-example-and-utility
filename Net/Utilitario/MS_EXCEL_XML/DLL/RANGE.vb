Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class RANGE
    Inherits BASE
    Private RANGE_ As String
    Private C1F1_ As Boolean
    Private WORKSHEET_ As WORKSHEET
    Private COLUMN_1_ As Integer
    Private COLUMN_2_ As Integer
    Private ROW_1_ As Integer
    Private ROW_2_ As Integer
    Protected Friend Function A_Texto() As String
        Dim TX_WORKSHEET As String = ""
        If Not WORKSHEET_ Is Nothing Then
            TX_WORKSHEET = WORKSHEET_.NAME & "!"
        End If
        If C1F1_ = True Then
            RANGE_ = TX_WORKSHEET & "R" & ROW_1_ & "C" & COLUMN_1_ & ":R" & ROW_2_ & "C" & COLUMN_2_
        ElseIf C1F1_ = False Then
            RANGE_ = TX_WORKSHEET & "R[" & ROW_1_ & "]C[" & COLUMN_1_ & "]:R[" & ROW_2_ & "]C[" & COLUMN_2_ & "]"
        End If
        Return RANGE_
    End Function
    Public Sub New(ByVal COLUMN_1__ As Integer, ByVal COLUMN_2__ As Integer, ByVal ROW_1__ As Integer, ByVal ROW_2__ As Integer, Optional ByVal WORKSHEET__ As WORKSHEET = Nothing, Optional ByVal C1F1__ As Boolean = True)
        COLUMN_1_ = COLUMN_1__
        COLUMN_2_ = COLUMN_2__
        ROW_1_ = ROW_1__
        ROW_2_ = ROW_2__
        WORKSHEET_ = WORKSHEET__
        C1F1_ = C1F1__
    End Sub
End Class