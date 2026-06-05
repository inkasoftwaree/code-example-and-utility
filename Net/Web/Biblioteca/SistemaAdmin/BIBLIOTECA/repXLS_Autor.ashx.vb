Option Explicit On
Option Strict On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE.BE_BASE, BE, BL
Imports System.Web
Imports System.Web.Services
Imports System.Web.SessionState

Public Class repXLS_Autor
    Implements System.Web.IHttpHandler, IReadOnlySessionState

    Private MS_EXCEL_HTML As MS_EXCEL_HTML.WORKBOOK
    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        context.Response.Clear()
        context.Response.Buffer = True
        context.Response.ContentType = "application/vnd.ms-excel"
        context.Response.AppendHeader("Content-disposition", "attachment; filename=AUTORES.xls")
        context.Response.Write(Listar_Autores(fCambiaMayusculas(context.Request("TX_AUTOR"))))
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


    Private Function Listar_Autores(ByVal TX_AUTOR As String) As String
        Dim sb As New System.Text.StringBuilder("")
        Dim BL_AUTOR As New BL.BL_AUTOR
        Dim BE_AUTOR As New BE.BE_AUTOR
        Dim I As Integer
        Try
            MS_EXCEL_HTML.AUTOR = MEE.TX_USUARIO
            MS_EXCEL_HTML.COMPANIA = "SysForOffice"
            MS_EXCEL_HTML.TITULO = "REPORTE DE AUTORES"
            MS_EXCEL_HTML.NOMBRE_HOJA = "AUTORES"
            Estilos()

            BE_AUTOR.TX_AUTOR = TX_AUTOR
            Dim _RESULTADO As List(Of BE.BE_AUTOR) = BL_AUTOR.LST(BE_AUTOR)
            _RESULTADO.Sort(New Sorter(Of BE.BE_AUTOR)("ID_AUTOR ASC"))

            sb.Append("<thead>")

            sb.Append("<tr>")
            sb.Append("<th colspan=7 >REPORTE DE AUTORES AL " & Date.Now.ToString & "</th>")
            sb.Append("</tr>")

            sb.Append("<tr>")

            sb.Append("<td nowrap=""true"" >CODIGO</td>")
            sb.Append("<td nowrap=""true"" >NOMBRE AUTOR</td>")
            sb.Append("<td nowrap=""true"" >NACIMIENTO</td>")
            sb.Append("<td nowrap=""true"" >PAGINA WEB</td>")
            sb.Append("<td nowrap=""true"" >COMENTARIO</td>")
            sb.Append("<td nowrap=""true"" >CANTIDAD LIBROS ENLAZADOS</td>")
            sb.Append("<td nowrap=""true"" >ESTADO</td>")
            sb.Append("</tr>")
            sb.Append("</thead>")

            sb.Append("</tbody>")
            Dim tx_cabeza As String = ""
            Dim qt_filas As Integer = 0
            For I = 0 To _RESULTADO.Count - 1
                qt_filas = qt_filas + 1
                sb.Append("<tr>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(Dame_Texto(_RESULTADO.Item(I).ID_AUTOR)) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(_RESULTADO.Item(I).TX_AUTOR) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(Fecha(_RESULTADO.Item(I).FE_NACIMIENTO)) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(Dame_Texto(_RESULTADO.Item(I).TX_URL)) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(_RESULTADO.Item(I).TX_COMENTARIO) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(Dame_Texto(_RESULTADO.Item(I).QT_MATERIALES)) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(If(_RESULTADO.Item(I).ID_EST_REG = 1, "ACTIVO", "INACTIVO")) & "</td>")
                sb.Append("</tr>")
            Next
            sb.Append("</tbody>")


            MS_EXCEL_HTML.PRINT_AREA("A", 1, "G", qt_filas + 2)
            'MS_EXCEL_HTML.ESCALA = 60
            MS_EXCEL_HTML.CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR = 2
            MS_EXCEL_HTML.FILAS_BLOQUEADAS = 2
            Return MS_EXCEL_HTML.Mostrar(sb).ToString


        Catch ex As Exception
            Throw ex
        Finally
            BL_AUTOR.Dispose()
            BL_AUTOR = Nothing
            BE_AUTOR.Dispose()
            BE_AUTOR = Nothing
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