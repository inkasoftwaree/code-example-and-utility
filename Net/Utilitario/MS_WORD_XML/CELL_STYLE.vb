Option Explicit On 
Option Strict On
Imports System.Text
Public Class CELL_STYLE
    Inherits BASE

    Private Constante_ As CONSTANTE
    Private TIPO_BORDE_ As E_BORDE
    Private QT_ANCHO_BORDE_SZ_ As Integer
    Private QT_ANCHO_BORDE_BDRWIDTH_ As Integer
    Private NO_COLOR_BORDE_ As String

    Private FL_BORDE_ARRIBA_ As Boolean
    Private FL_BORDE_IZQUIERDA_ As Boolean
    Private FL_BORDE_ABAJO_ As Boolean
    Private FL_BORDE_DERECHA_ As Boolean

    Private QT_ANCHO_CELDA_ As Integer
    Private QT_COLUMNAS_UNIDAS_ As Integer
    Private FL_FILAS_UNIDAS_ As Boolean
    Private FL_PRIMERA_FILA_ As Boolean
    Private ALINEACION_VERTICAL_ As E_VERTICAL_ALIGNMENT

    Private Const QT_UNI_BORDE_SZ_ As Integer = 4
    Private Const QT_UNI_BORDE_BDRWIDTH_ As Integer = 10

    Private NO_COLOR_CELDA_ As String

    Public WriteOnly Property NO_COLOR_CELDA() As String
        Set(ByVal Value As String)
            NO_COLOR_CELDA_ = Value
        End Set
    End Property

    Private Function TX_COLOR_CELDA() As String
        If NO_COLOR_CELDA_.Length > 0 Then
            Return "<w:shd w:val='clear' w:color='auto' w:fill='" & NO_COLOR_CELDA_ & "'/>"
        Else
            Return ""
        End If
    End Function

    Public WriteOnly Property TIPO_BORDE() As E_BORDE
        Set(ByVal Value As E_BORDE)
            TIPO_BORDE_ = Value
        End Set
    End Property

    Public WriteOnly Property QT_ANCHO_BORDE() As Integer
        Set(ByVal Value As Integer)
            QT_ANCHO_BORDE_SZ_ = QT_UNI_BORDE_SZ_ * Value
            QT_ANCHO_BORDE_BDRWIDTH_ = QT_UNI_BORDE_BDRWIDTH_ * Value
        End Set
    End Property

    Public WriteOnly Property NO_COLOR_BORDE() As String
        Set(ByVal Value As String)
            NO_COLOR_BORDE_ = Value
        End Set
    End Property

    Private Function FL_BORDE() As Boolean
        If TIPO_BORDE_ <> E_BORDE.Simple Or QT_ANCHO_BORDE_SZ_ > 0 Or NO_COLOR_BORDE_ <> "auto" Then
            Return True
        Else
            Return False
        End If
    End Function
    Private Function TX_FILAS_UNIDAS() As String
        If FL_FILAS_UNIDAS_ = True Then
            If FL_PRIMERA_FILA_ = True Then
                Return "<w:vmerge w:val='restart'/>"
            Else
                Return "<w:vmerge />"
            End If
        Else
            Return ""
        End If
    End Function

    Public WriteOnly Property FL_FILAS_UNIDAS(Optional ByVal FL_PRIMERA_FILA__ As Boolean = False) As Boolean
        Set(ByVal Value As Boolean)
            FL_FILAS_UNIDAS_ = Value
            FL_PRIMERA_FILA_ = FL_PRIMERA_FILA__
        End Set
    End Property
    Public WriteOnly Property QT_COLUMNAS_UNIDAS() As Integer
        Set(ByVal Value As Integer)
            QT_COLUMNAS_UNIDAS_ = Value
        End Set
    End Property
    Private Function TX_COLUMNAS_UNIDAS() As String
        If QT_COLUMNAS_UNIDAS_ > 0 Then
            Return "<w:gridSpan w:val='" & QT_COLUMNAS_UNIDAS_ & "'/>"
        Else
            Return ""
        End If
    End Function
    Public WriteOnly Property QT_ANCHO_CELDA() As Integer
        Set(ByVal Value As Integer)
            QT_ANCHO_CELDA_ = Value
        End Set
    End Property

    Private Function TX_ANCHO_CELDA() As String
        If QT_ANCHO_CELDA_ > 0 Then
            Return "<w:tcW w:w='" & QT_ANCHO_CELDA_ & "' w:type='pct'/>"
        Else
            Return ""
        End If
    End Function

    Public WriteOnly Property ALINEACION_VERTICAL() As E_VERTICAL_ALIGNMENT
        Set(ByVal Value As E_VERTICAL_ALIGNMENT)
            ALINEACION_VERTICAL_ = Value
        End Set
    End Property
    Private ReadOnly Property TX_ALINEACION_VERTICAL() As String
        Get
            If ALINEACION_VERTICAL_ <> E_VERTICAL_ALIGNMENT.NONE Then
                Return "<w:vAlign w:val='" & Constante_.Alineacion_Vertical(ALINEACION_VERTICAL_) & "'/>"
            Else
                Return ""
            End If
        End Get
    End Property

    Protected Friend Function A_Texto() As String
        Dim sb As New StringBuilder
        Try
            sb.Append("<w:tcPr>" & Microsoft.VisualBasic.vbCrLf)
            sb.Append(TX_ANCHO_CELDA)
            sb.Append(TX_ALINEACION_VERTICAL)
            sb.Append(TX_FILAS_UNIDAS)
            sb.Append(TX_COLUMNAS_UNIDAS)
            sb.Append(TX_COLOR_CELDA)
            If FL_BORDE() = True Then
                sb.Append("<w:tcBorders>" & Microsoft.VisualBasic.vbCrLf)
                If FL_BORDE_ARRIBA_ = True Then
                    sb.Append("<w:top w:val='" & Constante_.Border(TIPO_BORDE_) & "' w:sz='" & QT_ANCHO_BORDE_SZ_.ToString & "' wx:bdrwidth='" & QT_ANCHO_BORDE_BDRWIDTH_.ToString & "' w:space='0' w:color='" & NO_COLOR_BORDE_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
                End If
                If FL_BORDE_DERECHA_ = True Then
                    sb.Append("<w:left w:val='" & Constante_.Border(TIPO_BORDE_) & "' w:sz='" & QT_ANCHO_BORDE_SZ_.ToString & "' wx:bdrwidth='" & QT_ANCHO_BORDE_BDRWIDTH_.ToString & "' w:space='0' w:color='" & NO_COLOR_BORDE_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
                End If
                If FL_BORDE_ABAJO_ = True Then
                    sb.Append("<w:bottom w:val='" & Constante_.Border(TIPO_BORDE_) & "' w:sz='" & QT_ANCHO_BORDE_SZ_.ToString & "' wx:bdrwidth='" & QT_ANCHO_BORDE_BDRWIDTH_.ToString & "' w:space='0' w:color='" & NO_COLOR_BORDE_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
                End If
                If FL_BORDE_DERECHA_ = True Then
                    sb.Append("<w:right w:val='" & Constante_.Border(TIPO_BORDE_) & "' w:sz='" & QT_ANCHO_BORDE_SZ_.ToString & "' wx:bdrwidth='" & QT_ANCHO_BORDE_BDRWIDTH_.ToString & "' w:space='0' w:color='" & NO_COLOR_BORDE_ & "'/>" & Microsoft.VisualBasic.vbCrLf)
                End If
                'sb.Append("<w:noWrap/>" & Microsoft.VisualBasic.vbCrLf)
                sb.Append("</w:tcBorders>" & Microsoft.VisualBasic.vbCrLf)
            End If
            sb.Append("</w:tcPr>" & Microsoft.VisualBasic.vbCrLf)
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New(Optional ByVal TIPO_BORDE__ As E_BORDE = E_BORDE.Simple, _
                   Optional ByVal QT_ANCHO_BORDE__ As Integer = 1, _
                   Optional ByVal FL_BORDE_ARRIBA__ As Boolean = False, _
                   Optional ByVal FL_BORDE_ABAJO__ As Boolean = False, _
                   Optional ByVal FL_BORDE_DERECHA__ As Boolean = False, _
                   Optional ByVal FL_BORDE_IZQUIERDA__ As Boolean = False, _
                   Optional ByVal NO_COLOR_BORDE__ As String = "auto", _
                   Optional ByVal QT_ANCHO_CELDA__ As Integer = 0, _
                   Optional ByVal QT_COLUMNAS_UNIDAS__ As Integer = 0, _
                   Optional ByVal FL_FILAS_UNIDAS__ As Boolean = False, _
                   Optional ByVal FL_PRIMERA_FILA__ As Boolean = False, _
                   Optional ByVal ALINEACION_VERTICAL__ As E_VERTICAL_ALIGNMENT = E_VERTICAL_ALIGNMENT.NONE, _
                   Optional ByVal NO_COLOR_CELDA__ As String = "")

        QT_ANCHO_CELDA_ = QT_ANCHO_CELDA__
        QT_COLUMNAS_UNIDAS_ = QT_COLUMNAS_UNIDAS__
        FL_FILAS_UNIDAS_ = FL_FILAS_UNIDAS__
        FL_PRIMERA_FILA_ = FL_PRIMERA_FILA__
        ALINEACION_VERTICAL_ = ALINEACION_VERTICAL__
        NO_COLOR_CELDA_ = NO_COLOR_CELDA__

        TIPO_BORDE_ = TIPO_BORDE__
        NO_COLOR_BORDE_ = NO_COLOR_BORDE__
        QT_ANCHO_BORDE_SZ_ = QT_UNI_BORDE_SZ_ * QT_ANCHO_BORDE__
        QT_ANCHO_BORDE_BDRWIDTH_ = QT_UNI_BORDE_BDRWIDTH_ * QT_ANCHO_BORDE__

        FL_BORDE_ARRIBA_ = FL_BORDE_ARRIBA__
        FL_BORDE_IZQUIERDA_ = FL_BORDE_IZQUIERDA__
        FL_BORDE_ABAJO_ = FL_BORDE_ABAJO__
        FL_BORDE_DERECHA_ = FL_BORDE_DERECHA__

        Constante_ = New CONSTANTE
    End Sub

End Class