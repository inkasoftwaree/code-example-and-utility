Option Explicit On 
Option Strict On
Imports System.Text
Public Class TABLE
    Inherits BASE
    Private FILA_() As TABLE_ROW = New TABLE_ROW() {}
    Private QT_SALTOS_ As Integer
    Private QT_ANCHO_ As Integer
    Private SALTO_ As E_TYPE_JUMPS = E_TYPE_JUMPS.NONE
    Private Constante_ As CONSTANTE
    Private QT_TAB_INDENTADO_ As Integer
    Private ALINEACION_ As E_HORIZONTAL_ALIGNMENT = E_HORIZONTAL_ALIGNMENT.NONE
    Private PARRAFO_ As PARAGRAPH
    Public Sub ADD_PARAGRAPH(ByVal PARAGRAPH__ As PARAGRAPH)
        PARRAFO_ = PARAGRAPH__
    End Sub

    Public WriteOnly Property ALINEACION() As E_HORIZONTAL_ALIGNMENT
        Set(ByVal Value As E_HORIZONTAL_ALIGNMENT)
            ALINEACION_ = Value
        End Set
    End Property

    Public Function Agregar_Fila(ByVal FILA__() As TABLE_ROW) As TABLE_ROW
        Try
            FILA_ = FILA__
            Return FILA_(FILA_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ADD_ROW(ByVal FILA__ As TABLE_ROW) As TABLE_ROW
        Try
            ReDim Preserve FILA_(FILA_.Length)
            FILA_(FILA_.Length - 1) = FILA__
            Return FILA_(FILA_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ADD_ROW() As TABLE_ROW
        Try
            ReDim Preserve FILA_(FILA_.Length)
            FILA_(FILA_.Length - 1) = New TABLE_ROW
            Return FILA_(FILA_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub SALTO(ByVal SALTO__ As E_TYPE_JUMPS, ByVal QT_SALTOS__ As Integer)
        SALTO_ = SALTO__
        QT_SALTOS_ = QT_SALTOS__
    End Sub
    Public Sub New(ByVal QT_ANCHO__ As Integer, _
                   ByVal ALINEACION__ As E_HORIZONTAL_ALIGNMENT)
        Constante_ = New CONSTANTE
        'FILA_ = Nothing
        QT_TAB_INDENTADO_ = 0
        QT_ANCHO_ = QT_ANCHO__
        ALINEACION_ = ALINEACION__
        'PARRAFO_ = Nothing
    End Sub
    Public Sub New(ByVal QT_TAB_INDENTADO__ As Integer, _
                   ByVal QT_ANCHO__ As Integer, _
                   ByVal ALINEACION__ As E_HORIZONTAL_ALIGNMENT)
        Constante_ = New CONSTANTE
        'FILA_ = Nothing
        QT_TAB_INDENTADO_ = QT_TAB_INDENTADO__
        QT_ANCHO_ = QT_ANCHO__
        ALINEACION_ = ALINEACION__
        '        PARRAFO_ = Nothing
    End Sub

    Public Sub New(ByVal FILA__() As TABLE_ROW)
        Constante_ = New CONSTANTE
        FILA_ = FILA__
        QT_TAB_INDENTADO_ = 0
        QT_ANCHO_ = 0
        ALINEACION_ = E_HORIZONTAL_ALIGNMENT.NONE
        'PARRAFO_ = Nothing
    End Sub
    Public Sub New()
        Constante_ = New CONSTANTE
        'FILA_ = Nothing
        QT_TAB_INDENTADO_ = 0
        QT_ANCHO_ = 0
        ALINEACION_ = E_HORIZONTAL_ALIGNMENT.NONE
        'PARRAFO_ = Nothing
    End Sub

    Protected Friend Function A_Texto() As String
        Try
            Dim sb As New StringBuilder
            sb.Append("<w:tbl>")
            'Estilos de la Tabla
            sb.Append("<w:tblPr>")
            sb.Append("<w:tblStyle w:val='TablaPredeterminado'/>")
            If QT_ANCHO_ > 0 Then
                sb.Append("<w:tblW w:w='" & QT_ANCHO_ & "' w:type='pct'/>")
            Else
                sb.Append("<w:tblW w:w='0' w:type='auto'/>")
            End If


            If QT_TAB_INDENTADO_ > 0 Then
                sb.Append("<w:tblInd w:w='" & QT_TAB_INDENTADO_ * Constante_.QT_ANCHO_COLUMNA_TAB_TWIP & "' w:type='dxa' />")
            End If
            If ALINEACION_ <> E_HORIZONTAL_ALIGNMENT.NONE Then
                sb.Append("<w:jc w:val='" & Constante_.Alineacion_Horizontal(ALINEACION_) & "' />")
            End If

            sb.Append("</w:tblPr>")

            If Not FILA_ Is Nothing Then
                Dim f As TABLE_ROW
                For Each f In FILA_
                    sb.Append(f.DAME_FILA)
                Next f
            End If


            Dim i As Integer = 0

            sb.Append("</w:tbl>")

            If SALTO_ <> E_TYPE_JUMPS.NONE Then

                If SALTO_ = E_TYPE_JUMPS.LINE Then
                    For i = 0 To QT_SALTOS_ - 1
                        sb.Append("<w:p></w:p>")
                    Next
                End If

                If SALTO_ = E_TYPE_JUMPS.PAGE Then
                    sb.Append("<w:p>" & Microsoft.VisualBasic.vbCrLf)
                    sb.Append("<w:r>" & Microsoft.VisualBasic.vbCrLf)
                    For i = 0 To QT_SALTOS_ - 1
                        sb.Append("<w:br w:type='page'/>")
                    Next
                    sb.Append("</w:r>" & Microsoft.VisualBasic.vbCrLf)
                    sb.Append("</w:p>" & Microsoft.VisualBasic.vbCrLf)
                End If

            End If

            If Not PARRAFO_ Is Nothing Then
                sb.Append(PARRAFO_.A_Texto)
            End If

            Return sb.ToString
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
