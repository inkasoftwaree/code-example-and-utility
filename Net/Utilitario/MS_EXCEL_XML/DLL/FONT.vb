Option Explicit On 
Option Strict On
Imports System.Text
Public Class FONT
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private FL_NEGRITA_ As Boolean
    Private FL_SUBRAYADO_ As Boolean
    Private FL_ITALICA_ As Boolean
    Private QT_TAMANO_LETRA_ As Double
    Private NO_FAMILIA_ As String
    Private COLOR_ As COLOR

    Public Property QT_TAMANO_LETRA() As Double
        Set(ByVal Value As Double)
            QT_TAMANO_LETRA_ = Value
        End Set
        Get
            Return QT_TAMANO_LETRA_
        End Get
    End Property

    Public Property COLOR() As COLOR
        Set(ByVal Value As COLOR)
            COLOR_ = Value
        End Set
        Get
            Return COLOR_
        End Get
    End Property
    Public Property NO_FAMILIA() As String
        Set(ByVal Value As String)
            NO_FAMILIA_ = Value
        End Set
        Get
            Return NO_FAMILIA_
        End Get
    End Property
    Public Property FL_ITALICA() As Boolean
        Set(ByVal Value As Boolean)
            FL_ITALICA_ = Value
        End Set
        Get
            Return FL_ITALICA_
        End Get
    End Property
    Public Property FL_NEGRITA() As Boolean
        Set(ByVal Value As Boolean)
            FL_NEGRITA_ = Value
        End Set
        Get
            Return FL_NEGRITA_
        End Get
    End Property
    Public Property FL_SUBRAYADO() As Boolean
        Set(ByVal Value As Boolean)
            FL_SUBRAYADO_ = Value
        End Set
        Get
            Return FL_SUBRAYADO_
        End Get
    End Property


    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New Text.StringBuilder
            Dim TX_NEGRITA As String = ""
            Dim TX_SUBRAYADO As String = ""
            Dim TX_ITALICA_ As String = ""
            Dim TX_TAMANO_LETRA_ As String = ""
            Dim TX_COLOR_ As String = ""

            If FL_NEGRITA_ = True Then
                TX_NEGRITA = " ss:Bold='1' "
            End If
            If FL_SUBRAYADO_ = True Then
                TX_SUBRAYADO = " ss:Underline='Single' "
            End If
            If FL_ITALICA_ = True Then
                TX_ITALICA_ = " ss:Italic='1' "
            End If
            If QT_TAMANO_LETRA_ > 0 Then
                TX_TAMANO_LETRA_ = " ss:Size='" & QT_TAMANO_LETRA_ & "' "
            End If
            'If NO_FAMILIA_ Then

            'End If
            If Not COLOR_ Is Nothing Then
                TX_COLOR_ = " ss:Color='" & COLOR_.A_Texto & "' "
            End If

            If NO_FAMILIA_.Length > 0 Then
                sb.Append("<Font ss:FontName='" & NO_FAMILIA_ & "' " & TX_NEGRITA & TX_SUBRAYADO & TX_ITALICA_ & TX_TAMANO_LETRA_ & TX_COLOR_ & " />" & Microsoft.VisualBasic.vbCrLf)

            Else
                Return ""
            End If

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


    Public Sub New(ByVal FL_NEGRITA__ As Boolean, _
                    ByVal FL_SUBRAYADO__ As Boolean, _
                    ByVal FL_ITALICA__ As Boolean, _
                    ByVal QT_TAMANO_LETRA__ As Double, _
                    ByVal NO_FAMILIA__ As String, _
                     ByVal COLOR__ As COLOR)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = FL_NEGRITA__
        FL_SUBRAYADO_ = FL_SUBRAYADO__
        FL_ITALICA_ = FL_ITALICA__
        QT_TAMANO_LETRA_ = QT_TAMANO_LETRA__
        NO_FAMILIA_ = NO_FAMILIA__
        COLOR_ = COLOR__
    End Sub

    Public Sub New(ByVal FL_NEGRITA__ As Boolean)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = FL_NEGRITA__
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 10
        NO_FAMILIA_ = "Arial"
        COLOR_ = Nothing
    End Sub

    Public Sub New()
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = False
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 10
        NO_FAMILIA_ = "Arial"
        COLOR_ = Nothing
    End Sub

    Public Sub New(ByVal COLOR__ As COLOR)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = False
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 10
        NO_FAMILIA_ = "Arial"
        COLOR_ = COLOR__
    End Sub
End Class
