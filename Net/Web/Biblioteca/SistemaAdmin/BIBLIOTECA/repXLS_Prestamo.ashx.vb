Option Explicit On
Option Strict On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE.BE_BASE, BE, BL
Imports System.Web
Imports System.Web.Services
Imports System.Web.SessionState

Public Class repXLS_Prestamo
    Implements System.Web.IHttpHandler, IReadOnlySessionState
    Private MS_EXCEL_HTML As MS_EXCEL_HTML.WORKBOOK
    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest

        context.Response.Clear()

        context.Response.Buffer = True
        context.Response.ContentType = "application/vnd.ms-excel"
        context.Response.AppendHeader("Content-disposition", "attachment; filename=EDITORIAL.xls")
        context.Response.Write(pMostrar(Dame_Entero(context.Request("ID_MATERIAL")), Dame_Texto(context.Request("FE_INICIAL")), Dame_Texto(context.Request("FE_FINAL")), Dame_Entero(context.Request("ID_CLIENTE"))))

        context.Response.Charset = "UTF-8"
        context.Response.ContentEncoding = System.Text.Encoding.UTF8
        context.Response.End()

    End Sub
    Private Sub Estilos()
        Dim tbl As New MS_EXCEL_HTML.STYLE("tbl", "font-family: normal 10pt Arial,Helvica;text-align: left;border-collapse: collapse;border: 1px;width: 100%;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl)

        Dim tbl_thead_th As New MS_EXCEL_HTML.STYLE("tbl thead th", "font: bold 11pt Arial,Helvica;color: #ffffff;text-align: center;background-color: #113b63;border: 1px dotted #666666;padding:5px;height:45px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_thead_th)

        Dim tbl_thead_td As New MS_EXCEL_HTML.STYLE("tbl thead td", "font: bold 10pt Arial,Helvica;color: #ffffff;text-align: left;background-color: #113b63;border: 1px dotted #666666;padding:5px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_thead_td)

        Dim tbl_tbody_th As New MS_EXCEL_HTML.STYLE("tbl tbody th", "font: normal 10pt Arial,Helvica;color: #7a4d0b;text-align: left;background-color: #ffffff;border: 1px dotted #666666;padding:3px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_tbody_th)

        Dim tbl_tbody_td As New MS_EXCEL_HTML.STYLE("tbl tbody td", "font: normal 10pt Arial,Helvica;color: #000000;text-align: left;background-color: #FFFFFF;border: 1px dotted #666666;padding:3px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_tbody_td)

    End Sub
    Private Function pMostrar(ByVal ID_MATERIAL As Integer, ByVal FE_INICIAL As String, ByVal FE_FINAL As String, ByVal ID_CLIENTE As Integer) As String
        Dim sb As New System.Text.StringBuilder("")
        Dim BL_PRESTAMO_DETALLE As New BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO As New BE_PRESTAMO
        Try
            MS_EXCEL_HTML.AUTOR = MEE.TX_USUARIO
            MS_EXCEL_HTML.COMPANIA = "SysForOffice"
            MS_EXCEL_HTML.TITULO = "REPORTE DE PRESTAMOS"
            MS_EXCEL_HTML.NOMBRE_HOJA = "PRESTAMOS"

            BE_PRESTAMO.ID_MATERIAL = ID_MATERIAL
            BE_PRESTAMO.ID_CLIENTE = ID_CLIENTE
            BE_PRESTAMO.FE_INICIAL = FE_INICIAL
            BE_PRESTAMO.FE_FINAL = FE_FINAL

            Estilos()

            sb.Append("<thead>")

            sb.Append("<tr>")
            sb.Append("<th colspan=11 >REPORTE DE PRESTAMOS Y RESERVAS AL " & Date.Now.ToString & "</th>")
            sb.Append("</tr>")
            sb.Append("<tr>")
            sb.Append("<td colspan=""4"" >MATERIAL</td>")
            sb.Append("<td colspan=""3"" >ADQUISICION</td>")
            sb.Append("<td colspan=""3"" >FECHA</td>")
            sb.Append("<td rowspan=""2"" nowrap=""true"" >" & Traslado("CLIENTE") & "</td>")
            sb.Append("</tr>")

            sb.Append("<tr>")

            sb.Append("<td nowrap=""true"" >TIPO</td>")
            sb.Append("<td nowrap=""true"" >TITULO</td>")
            sb.Append("<td nowrap=""true"" >AUTOR</td>")
            sb.Append("<td nowrap=""true"" >EDITOR</td>")

            sb.Append("<td nowrap=""true"" >NUMERO</td>")
            sb.Append("<td nowrap=""true"" >PERIODO</td>")
            sb.Append("<td nowrap=""true"" >" & Traslado("AÑO") & "</td>")

            sb.Append("<td nowrap=""true"" >PRESTAMO</td>")
            sb.Append("<td nowrap=""true"" >DEVOLUCION</td>")
            sb.Append("<td nowrap=""true"" >DEVOLUCION EFECTIVA</td>")
            sb.Append("</tr>")
            sb.Append("</thead>")
            Dim qt_filas As Integer = 0
            sb.Append("<tbody>")
            sb.Append(BL_PRESTAMO_DETALLE.LST(BE_PRESTAMO))
            sb.Append("</tbody>")
            MS_EXCEL_HTML.PRINT_AREA("A", 1, "J", qt_filas + 2)
            MS_EXCEL_HTML.ESCALA = 90
            MS_EXCEL_HTML.CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR = 3
            MS_EXCEL_HTML.FILAS_BLOQUEADAS = 3
            Return MS_EXCEL_HTML.Mostrar(sb).ToString

        Catch ex As Exception
            Return "Error"
        Finally
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO.Dispose()
            BE_PRESTAMO = Nothing
        End Try
    End Function
    ReadOnly Property IsReusable() As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

    Public Sub New()
        MS_EXCEL_HTML = New MS_EXCEL_HTML.WORKBOOK
    End Sub
End Class