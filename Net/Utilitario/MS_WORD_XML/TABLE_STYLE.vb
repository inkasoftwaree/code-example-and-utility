Option Explicit On 
Option Strict On
Imports System.Text
Public Class TABLE_STYLE
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private ALINEACION_HORIZONTAL_ As E_HORIZONTAL_ALIGNMENT
    Private QT_ANCHO_ As Integer
    Public WriteOnly Property ALINEACION_HORIZONTAL() As E_HORIZONTAL_ALIGNMENT
        Set(ByVal Value As E_HORIZONTAL_ALIGNMENT)
            ALINEACION_HORIZONTAL_ = Value
        End Set
    End Property
    Public Function TX_ALINEACION_HORIZONTAL() As String
        If ALINEACION_HORIZONTAL_ <> E_HORIZONTAL_ALIGNMENT.NONE Then
            Return "   <w:jc w:val='" & Constante_.Alineacion_Horizontal(ALINEACION_HORIZONTAL_) & "'/>"
        Else
            Return ""
        End If
    End Function

    Public WriteOnly Property QT_ANCHO() As Integer
        Set(ByVal Value As Integer)
            QT_ANCHO_ = Value
        End Set
    End Property

    Public ReadOnly Property TX_ANCHO() As String
        Get
            If QT_ANCHO_ > 0 Then
                Return "<w:tblW w:w=" & QT_ANCHO_ & " w:type='pct'/>"
            Else
                Return ""
            End If
        End Get
    End Property

    Public Sub New(Optional ByVal ALINEACION_HORIZONTAL__ As E_HORIZONTAL_ALIGNMENT = E_HORIZONTAL_ALIGNMENT.NONE)
        ALINEACION_HORIZONTAL_ = ALINEACION_HORIZONTAL__
        Constante_ = New CONSTANTE
    End Sub
    Protected Overrides Sub Finalize()
        Constante_.Dispose()
        Constante_ = Nothing
        MyBase.Finalize()
    End Sub
End Class