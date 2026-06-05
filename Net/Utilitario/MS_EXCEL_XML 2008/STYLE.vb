Option Explicit On 
Option Strict On
Imports System.Text
Public Class STYLE
    Inherits BASE
    Private Constante_ As CONSTANTE
    Private ALINEACION_VERTICAL_ As E_VERTICAL_ALIGNMENT
    Private ALINEACION_HORIZONTAL_ As E_HORIZONTAL_ALIGNMENT
    Private NO_STYLE_NAME_ As String
    Private FONT_ As FONT
    Private PARENT_STYLE_NAME_ As STYLE
    Private TIPO_BORDE_ As E_BORDE
    Private QT_ANCHO_BORDE_ As Integer
    Private BORDER_COLOR_ As COLOR
    Private CELL_COLOR_ As COLOR
    Private NO_FORMATO_ As String
    Private WRAP_TEXT_ As Boolean

    Public ReadOnly Property PARENT_STYLE_NAME() As STYLE
        Get
            Return PARENT_STYLE_NAME_
        End Get
    End Property

    Public ReadOnly Property NO_STYLE_NAME() As String
        Get
            Return NO_STYLE_NAME_
        End Get
    End Property

    Public WriteOnly Property QT_ANCHO_BORDE() As Integer
        Set(ByVal Value As Integer)
            QT_ANCHO_BORDE_ = Value
        End Set
    End Property

    Private Function TX_COLOR_CELDA() As String
        Try
            If Not CELL_COLOR_ Is Nothing Then
                Return "<Interior ss:Color='" & CELL_COLOR_.A_Texto & "' ss:Pattern='Solid' />" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Private Function TX_BORDE() As String
        Dim sb As New StringBuilder
        Try
            Dim TX_ANCHO_BORDE_ As String = ""
            Dim TX_COLOR_BORDE_ As String = ""
            If QT_ANCHO_BORDE_ > 0 Then
                TX_ANCHO_BORDE_ = " ss:Weight='" & QT_ANCHO_BORDE_ & "' "
            End If

            If Not BORDER_COLOR_ Is Nothing Then

                TX_COLOR_BORDE_ = " ss:Color='" & BORDER_COLOR_.A_Texto & "' "

            End If

            If TIPO_BORDE_ <> E_BORDE.NONE Then
                sb.Append("<Borders>" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("<Border ss:Position='Bottom' ss:LineStyle='" & Constante_.Border(TIPO_BORDE_) & "' " & TX_ANCHO_BORDE_ & TX_COLOR_BORDE_ & " />" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("<Border ss:Position='Left' ss:LineStyle='" & Constante_.Border(TIPO_BORDE_) & "' " & TX_ANCHO_BORDE_ & TX_COLOR_BORDE_ & " />" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("<Border ss:Position='Right' ss:LineStyle='" & Constante_.Border(TIPO_BORDE_) & "' " & TX_ANCHO_BORDE_ & TX_COLOR_BORDE_ & " />" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("<Border ss:Position='Top' ss:LineStyle='" & Constante_.Border(TIPO_BORDE_) & "' " & TX_ANCHO_BORDE_ & TX_COLOR_BORDE_ & " />" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("</Borders>" & Microsoft.VisualBasic.vbCrLf)
            End If
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public WriteOnly Property NO_FORMATO() As String
        Set(ByVal Value As String)
            NO_FORMATO_ = Value
        End Set
    End Property
    Public WriteOnly Property CELL_COLOR() As COLOR
        Set(ByVal Value As COLOR)
            CELL_COLOR_ = Value
        End Set
    End Property


    Public WriteOnly Property TIPO_BORDE() As E_BORDE
        Set(ByVal Value As E_BORDE)
            TIPO_BORDE_ = Value
        End Set
    End Property

    Public WriteOnly Property BORDER_COLOR() As COLOR
        Set(ByVal Value As COLOR)
            BORDER_COLOR_ = Value
        End Set
    End Property

    Private ReadOnly Property TX_ALINEACION() As String
        Get
            Dim TX_ALINEACION_HORIZONTAL As String = ""
            Dim TX_ALINEACION_VERTICAL As String = ""
            Dim TX_WRAP_TEXT As String = ""

            If WRAP_TEXT_ = True Then
                TX_WRAP_TEXT = " ss:WrapText='1' "
            End If

            If ALINEACION_VERTICAL_ <> E_VERTICAL_ALIGNMENT.NONE Then
                TX_ALINEACION_VERTICAL = " ss:Vertical='" & Constante_.Alineacion_Vertical(ALINEACION_VERTICAL_) & "' "
            End If
            If ALINEACION_HORIZONTAL_ <> E_HORIZONTAL_ALIGNMENT.NONE Then
                TX_ALINEACION_HORIZONTAL = " ss:Horizontal='" & Constante_.Alineacion_Horizontal(ALINEACION_HORIZONTAL_) & "' "
            End If
            If TX_ALINEACION_HORIZONTAL <> "" Or TX_ALINEACION_HORIZONTAL <> "" Or TX_WRAP_TEXT <> "" Then
                Return "<Alignment " & TX_ALINEACION_HORIZONTAL & TX_ALINEACION_VERTICAL & TX_WRAP_TEXT & " />" & Microsoft.VisualBasic.vbCrLf
            Else
                Return ""
            End If
        End Get
    End Property

    Protected Friend Function A_Texto() As String
        Dim sb As New StringBuilder
        Try
            Dim TX_STYLE_NAME_ As String = ""
            Dim TX_PARENT_STYLE_NAME_ As String = ""
            If Not PARENT_STYLE_NAME_ Is Nothing Then
                TX_PARENT_STYLE_NAME_ = " ss:Parent='" & PARENT_STYLE_NAME_.NO_STYLE_NAME & "' "
            End If

            If NO_STYLE_NAME_ = "Default" Then
                TX_STYLE_NAME_ = " ss:ID='" & NO_STYLE_NAME_ & "' ss:Name='Normal' "
            Else
                TX_STYLE_NAME_ = " ss:ID='" & NO_STYLE_NAME_ & "' "
            End If
            sb.Append("<Style " & TX_STYLE_NAME_ & TX_PARENT_STYLE_NAME_ & " >" & Microsoft.VisualBasic.vbCrLf)
            sb.Append(TX_ALINEACION)
            sb.Append(TX_BORDE)

            If Not FONT_ Is Nothing Then
                sb.Append(FONT_.A_Texto)
            End If

            sb.Append(TX_COLOR_CELDA)
            If NO_FORMATO_.Length > 0 Then
                sb.Append("<NumberFormat ss:Format='" & NO_FORMATO_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
            End If

            sb.Append("</Style>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    'Private ALINEACION_VERTICAL_ As E_VERTICAL_ALIGNMENT
    'Private ALINEACION_HORIZONTAL_ As E_HORIZONTAL_ALIGNMENT
    'Private NO_STYLE_NAME_ As String
    'Private FONT_ As FONT
    'Private TIPO_BORDE_ As E_BORDE
    'Private QT_ANCHO_BORDE_ As Integer
    'Private NO_COLOR_BORDE_ As String
    'Private FL_BORDE_ARRIBA_ As Boolean
    'Private FL_BORDE_IZQUIERDA_ As Boolean
    'Private FL_BORDE_ABAJO_ As Boolean
    'Private FL_BORDE_DERECHA_ As Boolean
    'Private NO_COLOR_CELDA_ As String
    'Private NO_FORMATO_ As String

    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                   ByVal FONT__ As FONT, _
                   ByVal TIPO_BORDE__ As E_BORDE, _
                   ByVal QT_ANCHO_BORDE__ As Integer, _
                   ByVal BORDER_COLOR__ As COLOR, _
                   ByVal ALINEACION_VERTICAL__ As E_VERTICAL_ALIGNMENT, _
                   ByVal ALINEACION_HORIZONTAL__ As E_HORIZONTAL_ALIGNMENT, _
                   ByVal CELL_COLOR__ As COLOR, _
                   ByVal NO_FORMATO__ As String, Optional ByVal WRAP_TEXT__ As Boolean = False)

        Constante_ = New CONSTANTE
        FONT_ = FONT__
        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__
        ALINEACION_VERTICAL_ = ALINEACION_VERTICAL__
        ALINEACION_HORIZONTAL_ = ALINEACION_HORIZONTAL__

        BORDER_COLOR_ = BORDER_COLOR__

        TIPO_BORDE_ = TIPO_BORDE__
        CELL_COLOR_ = CELL_COLOR__
        QT_ANCHO_BORDE_ = QT_ANCHO_BORDE__
        NO_FORMATO_ = NO_FORMATO__
        WRAP_TEXT_ = WRAP_TEXT__

    End Sub


    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                   ByVal NO_FORMATO__ As String, Optional ByVal WRAP_TEXT__ As Boolean = False)

        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__
        NO_FORMATO_ = NO_FORMATO__


        FONT_ = Nothing
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = E_HORIZONTAL_ALIGNMENT.NONE
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        CELL_COLOR_ = Nothing
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub

    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                   ByVal CELL_COLOR__ As COLOR, _
                   ByVal NO_FORMATO__ As String, Optional ByVal WRAP_TEXT__ As Boolean = False)

        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        CELL_COLOR_ = CELL_COLOR__
        NO_FORMATO_ = NO_FORMATO__


        FONT_ = Nothing
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = E_HORIZONTAL_ALIGNMENT.NONE
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        QT_ANCHO_BORDE_ = 0

        WRAP_TEXT_ = WRAP_TEXT__


    End Sub

    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                   ByVal CELL_COLOR__ As COLOR, Optional ByVal WRAP_TEXT__ As Boolean = False)

        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        CELL_COLOR_ = CELL_COLOR__
        NO_FORMATO_ = ""


        FONT_ = Nothing
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = E_HORIZONTAL_ALIGNMENT.NONE
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub
    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                      ByVal FONT__ As FONT, Optional ByVal WRAP_TEXT__ As Boolean = False)


        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        CELL_COLOR_ = Nothing
        NO_FORMATO_ = ""

        FONT_ = FONT__
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = E_HORIZONTAL_ALIGNMENT.NONE
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub

    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
                  ByVal FONT__ As FONT, ByVal CELL_COLOR__ As COLOR, Optional ByVal WRAP_TEXT__ As Boolean = False)


        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        NO_FORMATO_ = ""

        FONT_ = FONT__
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = E_HORIZONTAL_ALIGNMENT.NONE
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        CELL_COLOR_ = CELL_COLOR__
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub

    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
              ByVal FONT__ As FONT, ByVal CELL_COLOR__ As COLOR, ByVal ALINEACION_HORIZONTAL__ As E_HORIZONTAL_ALIGNMENT, Optional ByVal WRAP_TEXT__ As Boolean = False)


        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        CELL_COLOR_ = Nothing
        NO_FORMATO_ = ""

        FONT_ = FONT__
        ALINEACION_VERTICAL_ = E_VERTICAL_ALIGNMENT.NONE
        ALINEACION_HORIZONTAL_ = ALINEACION_HORIZONTAL__
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        CELL_COLOR_ = CELL_COLOR__
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub
    Public Sub New(ByVal NO_STYLE_NAME__ As String, ByVal PARENT_STYLE_NAME__ As STYLE, _
              ByVal FONT__ As FONT, ByVal CELL_COLOR__ As COLOR, ByVal ALINEACION_HORIZONTAL__ As E_HORIZONTAL_ALIGNMENT, ByVal ALINEACION_VERTICAL__ As E_VERTICAL_ALIGNMENT, Optional ByVal WRAP_TEXT__ As Boolean = False)


        Constante_ = New CONSTANTE

        NO_STYLE_NAME_ = NO_STYLE_NAME__
        PARENT_STYLE_NAME_ = PARENT_STYLE_NAME__

        CELL_COLOR_ = Nothing
        NO_FORMATO_ = ""

        FONT_ = FONT__
        ALINEACION_VERTICAL_ = ALINEACION_VERTICAL__
        ALINEACION_HORIZONTAL_ = ALINEACION_HORIZONTAL__
        BORDER_COLOR_ = Nothing
        TIPO_BORDE_ = E_BORDE.Continuous
        CELL_COLOR_ = CELL_COLOR__
        QT_ANCHO_BORDE_ = 0
        WRAP_TEXT_ = WRAP_TEXT__


    End Sub

End Class