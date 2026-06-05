Option Explicit On 
Option Strict On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE.BE_BASE
Partial Class wf_editorial_xls
    Inherits System.Web.UI.Page
    Private MS_EXCEL_HTML As MS_EXCEL_HTML.WORKBOOK


    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not Page.IsPostBack Then
            Response.Clear()
            Response.Buffer = True
            Response.ContentType = "application/vnd.ms-excel"
            Response.AppendHeader("Content-disposition", "attachment; filename=EDITORIAL.xls")
            Response.Write(p_Mostrar(Request("tx_editorial").ToString))
            Response.Charset = "UTF-8"
            Response.ContentEncoding = System.Text.Encoding.UTF8
            Response.End()
        End If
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
    Private Function p_Mostrar(ByVal tx_editorial As String) As String
        Dim sb As New System.Text.StringBuilder("")
        Dim BL_EDITORIAL As New BL.BL_EDITORIAL
        Dim BE_EDITORIAL As New BE.BE_EDITORIAL
        Dim I As Integer
        Try
            MS_EXCEL_HTML.AUTOR = MEE.TX_USUARIO
            MS_EXCEL_HTML.COMPANIA = "SysForOffice"
            MS_EXCEL_HTML.TITULO = "REPORTE DE EDITORIALES"
            MS_EXCEL_HTML.NOMBRE_HOJA = "EDITORIALES"

            tx_editorial = tx_editorial.ToUpper
            tx_editorial = tx_editorial.Replace("Á", "A")
            tx_editorial = tx_editorial.Replace("É", "E")
            tx_editorial = tx_editorial.Replace("Í", "I")
            tx_editorial = tx_editorial.Replace("Ó", "O")
            tx_editorial = tx_editorial.Replace("Ú", "U")
            BE_EDITORIAL.TX_EDITORIAL = tx_editorial
            Dim _RESULTADO As List(Of BE.BE_EDITORIAL) = BL_EDITORIAL.lst(BE_EDITORIAL)
            _RESULTADO.Sort(New Sorter(Of BE.BE_EDITORIAL)("TX_EDITORIAL ASC"))
            Estilos()

            sb.Append("<thead>")

            sb.Append("<tr>")
            sb.Append("<th colspan=2 >REPORTE DE EDITORIALES AL " & Date.Now.ToString & "</th>")
            sb.Append("</tr>")

            sb.Append("<tr>")

            sb.Append("<td nowrap=""true"" >ID_EDITORIAL</td>")
            sb.Append("<td nowrap=""true"" >EDITORIAL</td>")

            sb.Append("</tr>")

            sb.Append("</thead>")

            Dim qt_filas As Integer = 0
            sb.Append("<tbody>")
            Dim tx_cabeza As String = ""

            For I = 0 To _RESULTADO.Count - 1
                qt_filas = qt_filas + 1
                sb.Append("<tr>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(_RESULTADO.Item(I).ID_EDITORIAL.ToString) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(_RESULTADO.Item(I).TX_EDITORIAL) & "</td>")
                sb.Append("</tr>")
            Next

            sb.Append("</tbody>")

            MS_EXCEL_HTML.PRINT_AREA("A", 1, "R", qt_filas + 2)
            'MS_EXCEL_HTML.ESCALA = 60
            MS_EXCEL_HTML.CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR = 2
            MS_EXCEL_HTML.FILAS_BLOQUEADAS = 2
            Return MS_EXCEL_HTML.Mostrar(sb).ToString

        Catch ex As Exception
            Return "Error"
        Finally
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
        End Try
    End Function
    Public Sub New()
        MS_EXCEL_HTML = New MS_EXCEL_HTML.WORKBOOK
    End Sub
End Class