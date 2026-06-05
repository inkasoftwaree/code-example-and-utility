Option Strict On
Option Explicit On 
Imports System
Imports System.IO
Imports System.Text
Public Class DOCUMENT
    Inherits BASE
    Dim sb As StringBuilder = New StringBuilder
    Private NO_TITULO_ As String

    Private STYLE_() As STYLE = New STYLE() {}

    Private WORKSHEET_() As WORKSHEET = New WORKSHEET() {}

    Private NO_AUTOR_ As String
    Private NO_COMPANIA_ As String
    Private NO_ASUNTO_ As String
    Private NO_CATEGORIA_ As String
    Private Constante_ As CONSTANTE

    Public Function ADD_STYLE(ByVal STYLE__ As STYLE) As STYLE
        Try
            ReDim Preserve STYLE_(STYLE_.Length)
            STYLE_(STYLE_.Length - 1) = STYLE__
            Return STYLE_(STYLE_.Length - 1)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Overridable Sub ADD_WORKSHEET(ByVal WORKSHEET__ As WORKSHEET)
        ReDim Preserve WORKSHEET_(WORKSHEET_.Length)
        WORKSHEET_(WORKSHEET_.Length - 1) = WORKSHEET__
    End Sub
    Public Overridable Sub ADD_WORKSHEET(ByVal WORKSHEET__() As WORKSHEET)
        WORKSHEET_ = WORKSHEET__
    End Sub


    Public Property NO_ASUNTO() As String
        Get
            Return NO_ASUNTO_
        End Get
        Set(ByVal value As String)
            NO_ASUNTO_ = value
        End Set
    End Property
    Public Property NO_TITULO() As String
        Get
            Return NO_TITULO_
        End Get
        Set(ByVal value As String)
            NO_TITULO_ = value
        End Set
    End Property
    Public Property NO_CATEGORIA() As String
        Get
            Return NO_CATEGORIA_
        End Get
        Set(ByVal value As String)
            NO_CATEGORIA_ = value
        End Set
    End Property
    Public Property NO_AUTOR() As String
        Get
            Return NO_AUTOR_
        End Get
        Set(ByVal value As String)
            NO_AUTOR_ = value
        End Set
    End Property

    Public Property NO_COMPANIA() As String
        Get
            Return NO_COMPANIA_
        End Get
        Set(ByVal value As String)
            NO_COMPANIA_ = value
        End Set
    End Property

    Private Sub p_Agregar_Estilo_Por_Defeto()
        Dim f As New FONT
        Dim e As New STYLE("Default", Nothing, f, E_BORDE.NONE, 0, Nothing, E_VERTICAL_ALIGNMENT.BOTTOM, E_HORIZONTAL_ALIGNMENT.NONE, Nothing, "@")
        ReDim Preserve STYLE_(STYLE_.Length)
        STYLE_(STYLE_.Length - 1) = e
    End Sub


    Private Sub p_Carga()


        'Propiedades del Documento
        sb.Append("<?xml version='1.0'?>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<?mso-application progid='Excel.Sheet'?>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet'" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("xmlns:o='urn:schemas-microsoft-com:office:office'" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("xmlns:x='urn:schemas-microsoft-com:office:excel'" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("xmlns:ss='urn:schemas-microsoft-com:office:spreadsheet'" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("xmlns:html='http://www.w3.org/TR/REC-html40'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<DocumentProperties xmlns='urn:schemas-microsoft-com:office:office'>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Title>" & Me.NO_TITULO_ & "</Title>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Subject>" & Me.NO_ASUNTO_ & "</Subject>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Author>" & Me.NO_AUTOR_ & "</Author>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<LastAuthor>" & Me.NO_AUTOR_ & "</LastAuthor>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Created>" & Date.Now.ToString & "</Created>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Category>" & Me.NO_CATEGORIA_ & "</Category>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("<Company>" & Me.NO_COMPANIA_ & "</Company>" & Microsoft.VisualBasic.vbCrLf)
        sb.Append("</DocumentProperties>" & Microsoft.VisualBasic.vbCrLf)

        'Estilos
        p_Agregar_Estilo_Por_Defeto()
        sb.Append("<Styles>" & Microsoft.VisualBasic.vbCrLf)
        Dim s As STYLE
        For Each s In STYLE_
            sb.Append(s.A_Texto)
        Next s
        sb.Append("</Styles>" & Microsoft.VisualBasic.vbCrLf)


        Dim w As WORKSHEET
        For Each w In WORKSHEET_
            sb.Append(w.A_Texto)
        Next w

        sb.Append("</Workbook>")
    End Sub

    Public Function DISPLAY_REPORT() As String
        p_Carga()
        Return sb.ToString
    End Function

    Public Sub New(Optional ByVal SHEET_SIZE As E_TAMANO_HOJA = E_TAMANO_HOJA.A4, Optional ByVal DEFAULT_FONT__ As FONT = Nothing)
        Constante_ = New CONSTANTE
        NO_TITULO_ = "Reporte"
        NO_AUTOR_ = "Jonatán Abregu Chalco"
        NO_COMPANIA_ = "SOFJEOV"
    End Sub

End Class
