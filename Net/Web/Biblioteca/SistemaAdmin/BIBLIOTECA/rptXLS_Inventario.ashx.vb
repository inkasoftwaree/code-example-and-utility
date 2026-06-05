Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE.BE_BASE, BE, BL
Imports System.Web
Imports System.Web.Services
Imports System.Web.SessionState
Public Class rptXLS_Inventario
    Implements System.Web.IHttpHandler, IReadOnlySessionState
    Private MS_EXCEL_HTML As MS_EXCEL_HTML.WORKBOOK
    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        Dim BE_MATERIAL As New BE_MATERIAL
        context.Response.Clear()
        context.Response.Buffer = True
        context.Response.ContentType = "application/vnd.ms-excel"
        context.Response.AppendHeader("Content-disposition", "attachment; filename=INVENTARIO.xls")
        BE_MATERIAL = fDesSerializar(Of BE_MATERIAL)(BE_MATERIAL, Dame_Texto(context.Session("CRITERIO_INVENTARIO")))
        context.Response.Write(p_Inventario(BE_MATERIAL))
        context.Response.Charset = "UTF-8"
        context.Response.ContentEncoding = System.Text.Encoding.UTF8
        context.Response.End()
    End Sub
    Private Sub Estilos()
        Dim tbl As New MS_EXCEL_HTML.STYLE("tbl", "font-family: normal 10pt Arial,Helvica;text-align: left;border-collapse: collapse;border: 1px;width: 100%;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl)
        Dim tbl_thead_th As New MS_EXCEL_HTML.STYLE("tbl thead th", "font: bold 11pt Arial,Helvica;color: #ffffff;text-align: center;background-color: #113b63;border: 1px solid #666666;padding:5px;height:45px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_thead_th)
        Dim tbl_thead_td As New MS_EXCEL_HTML.STYLE("tbl thead td", "font: bold 10pt Arial,Helvica;color: #ffffff;text-align: left;background-color: #113b63;border: 1px solid #666666;padding:5px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_thead_td)
        Dim tbl_tbody_th As New MS_EXCEL_HTML.STYLE("tbl tbody th", "font: normal 10pt Arial,Helvica;color: #696969;text-align: left;background-color: #ffffff;border: thin solid #000000;padding:2px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_tbody_th)
        Dim tbl_tbody_td As New MS_EXCEL_HTML.STYLE("tbl tbody td", "font: normal 10pt Arial,Helvica;color: #000000;text-align: left;background-color: #FFFFFF;border: thin solid #000000;padding:2px;")
        MS_EXCEL_HTML.ANADIR_ESTILOS(tbl_tbody_td)
    End Sub
    Private Function p_Inventario(ByVal MATERIAL As BE_MATERIAL) As String
        Dim BL_INVENTARIO As New BL_INVENTARIO
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim BE_ADQUISICION As New BE_ADQUISICION
        Try
            MS_EXCEL_HTML.AUTOR = MEE.TX_USUARIO
            MS_EXCEL_HTML.COMPANIA = "SysForOffice"
            MS_EXCEL_HTML.TITULO = "REPORTE DE INVENTAIO"
            MS_EXCEL_HTML.NOMBRE_HOJA = "INVENTARIO"
            Dim sb As New System.Text.StringBuilder("")
            Dim LST_MATERIAL As List(Of BE_MATERIAL) = BL_INVENTARIO.LST(MATERIAL)
            LST_MATERIAL.Sort(New Sorter(Of BE_MATERIAL)("ID_TIPO_MATERIAL, ID_MATERIAL"))
            Estilos()
            sb.Append("<thead>")
            sb.Append("<tr>")
            sb.Append("<th colspan=7 >INVENTARIO AL " & Date.Now.ToString & "</th>")
            sb.Append("</tr>")
            sb.Append("<tr>")
            sb.Append("<td nowrap=""true"" >CODIGO</td>")
            sb.Append("<td nowrap=""true"" >CREACION</td>")
            sb.Append("<td nowrap=""true"" >TIPO</td>")
            'sb.Append("<td nowrap=""true"" >SIGNATURA</td>")
            sb.Append("<td nowrap=""true"" >TITULO</td>")
            sb.Append("<td nowrap=""true"" >AUTOR</td>")
            sb.Append("<td nowrap=""true"" >EDITOR</td>")
            sb.Append("<td nowrap=""true"" >" & Traslado("CANTIDAD DE ADQUISICIONES") & "</td>")
            sb.Append("</tr>")
            sb.Append("</thead>")
            Dim qt_filas As Integer = 0
            sb.Append("<tbody>")
            Dim tx_cabeza As String = ""
            For Each MAT As BE_MATERIAL In LST_MATERIAL
                sb.Append("<tr>")
                sb.Append("<td style=""mso-number-format:'@';"" " & tx_cabeza & " >" & Traslado(fCerosIzquierda(Dame_Texto(MAT.ID_MATERIAL), QT_CEROS_MATERIAL)) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.FE_CRE) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.TX_TIPO_MATERIAL) & "</td>")
                'sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.TX_SIGNATURA_MATERIAL) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.TX_TITULO_MATERIAL) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.TX_AUTOR_MATERIAL) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(MAT.PUB_PERIODICA_TX_EDITOR) & "</td>")
                sb.Append("<td " & tx_cabeza & " >" & Traslado(Dame_Texto(MAT.QT_ADQUISICIONES)) & "</td>")
                sb.Append("</tr>")
                If MATERIAL.FL_VER_ADQUISICIONES = True Then
                    BE_ADQUISICION.ID_MATERIAL = MAT.ID_MATERIAL
                    Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.LST(BE_ADQUISICION)
                    _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("TX_ANO, NU_ADQUISICION DESC"))
                    If _RESULTADO.Count > 0 Then
                        sb.Append("<tr>")
                        sb.Append("<td></td>")
                        sb.Append("<th>CODIGO</th>")
                        sb.Append("<th>NUMERO</th>")
                        sb.Append("<th>VOLUMEN</th>")
                        sb.Append("<th>" & Traslado("AÑO") & "</th>")
                        sb.Append("<th>FECHA ADQUISICION</th>")
                        sb.Append("<th>PERIODO</th>")
                        sb.Append("<th>FORMA DE INGRESO</th>")
                        sb.Append("<th>UBICACION</th>")
                        sb.Append("</tr>")
                        For Each _ITEM As BE_ADQUISICION In _RESULTADO
                            sb.Append("<tr>")
                            sb.Append("<td></td>")
                            sb.Append("<td style=""mso-number-format:'@';"" >" & Traslado(Dame_Texto(fCerosIzquierda(_ITEM.ID_ADQUISICION, QT_CEROS_MATERIAL))) & "</td>")
                            sb.Append("<td style=""mso-number-format:'@';"" >" & Traslado(Dame_Texto(fCerosIzquierda(_ITEM.NU_ADQUISICION, QT_CEROS_ADQUISICION))) & "</td>")
                            sb.Append("<td>" & Traslado(Dame_Texto(_ITEM.TX_VOLUMEN)) & "</td>")
                            sb.Append("<td>" & Traslado(Dame_Texto(_ITEM.TX_ANO)) & "</td>")
                            sb.Append("<td>" & Traslado(Fecha(_ITEM.FE_ADQUISICION)) & "</td>")
                            sb.Append("<td>" & Traslado(Dame_Texto(_ITEM.TX_PERIODO)) & "</td>")
                            sb.Append("<td>" & Traslado(Dame_Texto(_ITEM.TX_FORMA_INGRESO)) & "</td>")
                            sb.Append("<td>" & Traslado(Dame_Texto(_ITEM.TX_UBICACION)) & "</td>")
                            sb.Append("</tr>")
                        Next
                    End If
                End If
            Next
            MS_EXCEL_HTML.PRINT_AREA("A", 1, "R", qt_filas + 2)
            'MS_EXCEL_HTML.ESCALA = 60
            MS_EXCEL_HTML.CANTIDAD_FILAS_SUPERIORES_AL_IMPRIMIR = 2
            MS_EXCEL_HTML.FILAS_BLOQUEADAS = 2
            Return MS_EXCEL_HTML.Mostrar(sb).ToString
        Catch ex As Exception
            Return "Error"
        Finally
            BL_INVENTARIO.DISPOSE()
            BL_INVENTARIO = Nothing
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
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