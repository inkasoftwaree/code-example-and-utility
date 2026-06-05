Option Explicit On 
Option Strict On
Imports System.Text
Imports System.Drawing
Public Class FONT
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private FL_NEGRITA_ As Boolean
    Private FL_SUBRAYADO_ As Boolean
    Private FL_ITALICA_ As Boolean
    Private QT_TAMANO_LETRA_ As Double
    Private NO_FAMILIA_ As String
    Private COLOR_ As System.Drawing.Color

    Public Property COLOR() As System.Drawing.Color
        Set(ByVal Value As System.Drawing.Color)
            COLOR_ = Value
        End Set
        Get
            Return COLOR_
        End Get
    End Property

    Public Property QT_TAMANO_LETRA() As Double
        Set(ByVal Value As Double)
            QT_TAMANO_LETRA_ = Value
        End Set
        Get
            Return QT_TAMANO_LETRA_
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
    Private ReadOnly Property TX_FONT() As String
        Get
            If NO_FAMILIA_.Length > 0 Then
                'sb.Append("<w:sz w:val='" & (NU_TAMANO_LETRA_ * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
                'sb.Append("<w:sz-cs w:val='" & (NU_TAMANO_LETRA_ * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
                'return ""
                Return "<w:rFonts w:ascii='" & NO_FAMILIA_ & "' w:h-ansi='" & NO_FAMILIA_ & "' /><wx:font wx:val='" & NO_FAMILIA_ & "' />" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        End Get
    End Property
    Private ReadOnly Property TX_TAMANO_LETRA() As String
        Get
            If QT_TAMANO_LETRA_ > 0 Then
                'sb.Append("<w:sz w:val='" & (NU_TAMANO_LETRA_ * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
                'sb.Append("<w:sz-cs w:val='" & (NU_TAMANO_LETRA_ * 2).ToString & "'/>" & Microsoft.VisualBasic.vbCrLf)
                'return ""
                Return "<w:sz w:val='" & (QT_TAMANO_LETRA_ * 2).ToString & "'/><w:sz-cs w:val='" & QT_TAMANO_LETRA_ * 2 & "'/>" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        End Get
    End Property
    Public ReadOnly Property TX_ITALICA() As String
        Get
            If FL_ITALICA_ = True Then
                Return "<w:i/>" & Microsoft.VisualBasic.vbCrLf 'Falta
            Else
                Return ""
            End If
        End Get
    End Property
    Public ReadOnly Property TX_SUBRAYADO() As String
        Get
            If FL_SUBRAYADO_ = True Then
                Return "<w:u w:val='single'/>" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        End Get
    End Property
    Public ReadOnly Property TX_NEGRITA() As String
        Get
            If FL_NEGRITA_ = True Then
                Return "<w:b/>" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        End Get
    End Property
    Public ReadOnly Property TX_COLOR() As String
        Get
            If Not COLOR_.Equals(System.Drawing.Color.Empty) Then
                Return "<w:color w:val='" & Microsoft.VisualBasic.IIf(COLOR_.R > 0, Microsoft.VisualBasic.Hex(COLOR_.R), "00").ToString & Microsoft.VisualBasic.IIf(COLOR_.G > 0, Microsoft.VisualBasic.Hex(COLOR_.G), "00").ToString & Microsoft.VisualBasic.IIf(COLOR_.B > 0, Microsoft.VisualBasic.Hex(COLOR_.B), "00").ToString & "'/>"
            Else
                Return ""
            End If
        End Get
    End Property
    Protected Friend Function A_Texto() As String
        Try

            Dim sb As New System.Text.StringBuilder
            If FL_NEGRITA_ = True Or FL_SUBRAYADO_ = True Or FL_ITALICA_ = True Or QT_TAMANO_LETRA_ > 0 Or NO_FAMILIA_.Length > 0 Or _
               Not COLOR_.Equals(System.Drawing.Color.Empty) Then
                sb.Append("<w:rPr>" & Microsoft.VisualBasic.vbCrLf)
                sb.Append(TX_FONT)
                sb.Append(TX_NEGRITA)
                sb.Append(TX_SUBRAYADO)
                sb.Append(TX_ITALICA)
                sb.Append(TX_COLOR & Microsoft.VisualBasic.vbCrLf)
                sb.Append(TX_TAMANO_LETRA)
                sb.Append("</w:rPr>" & Microsoft.VisualBasic.vbCrLf)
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

    Public Sub New(ByVal NO_FAMILIA__ As String)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = False
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 0
        NO_FAMILIA_ = NO_FAMILIA__
        COLOR_ = Drawing.Color.Empty
    End Sub

    Public Sub New(ByVal COLOR__ As System.Drawing.Color)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = False
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 0
        NO_FAMILIA_ = ""
        COLOR_ = COLOR__
    End Sub

    Public Sub New(ByVal QT_TAMANO_LETRA__ As Double, _
                   ByVal NO_FAMILIA__ As String)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = False
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = QT_TAMANO_LETRA__
        NO_FAMILIA_ = NO_FAMILIA__
        COLOR_ = Drawing.Color.Empty
    End Sub

    Public Sub New(ByVal FL_NEGRITA__ As Boolean, _
                   ByVal FL_SUBRAYADO__ As Boolean, _
                   ByVal FL_ITALICA__ As Boolean, _
                   ByVal QT_TAMANO_LETRA__ As Double, _
                   ByVal NO_FAMILIA__ As String)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = FL_NEGRITA__
        FL_SUBRAYADO_ = FL_SUBRAYADO__
        FL_ITALICA_ = FL_ITALICA__
        QT_TAMANO_LETRA_ = QT_TAMANO_LETRA__
        NO_FAMILIA_ = NO_FAMILIA__
        COLOR_ = Drawing.Color.Empty
    End Sub

    Public Sub New(ByVal FL_NEGRITA__ As Boolean, _
                   ByVal FL_SUBRAYADO__ As Boolean, _
                   ByVal FL_ITALICA__ As Boolean)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = FL_NEGRITA__
        FL_SUBRAYADO_ = FL_SUBRAYADO__
        FL_ITALICA_ = FL_ITALICA__
        QT_TAMANO_LETRA_ = 0
        NO_FAMILIA_ = ""
        COLOR_ = Drawing.Color.Empty
    End Sub
    Public Sub New(ByVal FL_NEGRITA__ As Boolean)
        Constante_ = New CONSTANTE
        FL_NEGRITA_ = FL_NEGRITA__
        FL_SUBRAYADO_ = False
        FL_ITALICA_ = False
        QT_TAMANO_LETRA_ = 0
        NO_FAMILIA_ = ""
        COLOR_ = Drawing.Color.Empty
    End Sub
End Class
