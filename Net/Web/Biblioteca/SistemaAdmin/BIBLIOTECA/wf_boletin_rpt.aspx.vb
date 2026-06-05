Option Strict On
Option Explicit On 
Imports System.IO
Imports System.Text
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_boletin_rpt
    Inherits System.Web.UI.Page
    Private sb As StringBuilder = New StringBuilder
    Private Opc_Rep As New BE.BE_OPCIONES_BOLETIN
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not Page.IsPostBack Then
            Dim il As List(Of Object) = CType(Session("ucCriterioMaterial"), List(Of Object))
            Dim BE_MATERIAL As New BE_MATERIAL
            Dim BE_ANALITICO As New BE_ANALITICO
            BE_MATERIAL = fDesSerializar(Of BE_MATERIAL)(BE_MATERIAL, Dame_Texto(il.Item(0)))
            BE_ANALITICO = fDesSerializar(Of BE_ANALITICO)(BE_ANALITICO, Dame_Texto(il.Item(1)))

            pMostrarBoletin(BE_MATERIAL, BE_ANALITICO)
        End If
    End Sub

    Private Sub pMostrarBoletin(ByVal BE_MATERIAL As BE_MATERIAL, ByVal BE_ANALITICO As BE_ANALITICO)
        Dim BL_RPT_BOL_MATERIAL As New BL_RPT_BOL_MATERIAL
        Dim BL_RPT_BOL_ANALITICO As New BL_RPT_BOL_ANALITICO
        Dim o_page_base As New PageBase
        Try
            Response.AppendHeader("Content-Type", "application/msword")
            Response.AppendHeader("Content-disposition", "attachment; filename=myword.doc")
            sb.Append("<html " & _
                 "xmlns:o='urn:schemas-microsoft-com:office:office' " & _
                 "xmlns:w='urn:schemas-microsoft-com:office:word'" & _
                 "xmlns='http://www.w3.org/TR/REC-html40'>" & _
                 "<head><title>" & Traslado("Reporte de Boletín") & "</title>")

            sb.Append("<!--[if gte mso 9]>" & _
                                             "<xml>" & _
                                             "<o:DocumentProperties>" & _
                                             "<o:Created>" & Date.Now.ToString & "</o:Created>" & _
                                             "<o:Author>Sistema de Biblioteca</o:Author>" & _
                                             "<o:Company>SysForOffice</o:Company>" & _
                                             "<o:Description>" & Traslado("Reporte de Boletín de los Materiales Monográficos, Publicación Periodica, Analisis.") & "</o:Description>" & _
                                             "<o:Version>1.00</o:Version>" & _
                                             "</o:DocumentProperties>" & _
                                             "<w:WordDocument>" & _
                                             "<w:View>Print</w:View>" & _
                                             "<w:Zoom>90</w:Zoom>" & _
                                             "<w:DoNotOptimizeForBrowser/>" & _
                                             "</w:WordDocument>" & _
                                             "</xml>" & _
                                             "<![endif]-->")

            sb.Append("<style>" & _
                                    "<!-- /* Style Definitions */" & _
                                    "p.MsoFooter, li.MsoFooter, div.MsoFooter" & _
                                    "{margin:0in;" & _
                                    "margin-bottom:.0001pt;" & _
                                    "mso-pagination:widow-orphan;" & _
                                    "tab-stops:center 3.0in right 6.0in;" & _
                                    "font-size:11.0pt;}" & _
                                    ".tbl{text-align: left; " & _
                                    "border-collapse: collapse; " & _
                                    "border: 0px; " & _
                                    "width: 100%;  }" & _
                                    ".tbl tbody td" & _
                                    "{margin: 0px;" & _
                                    "	font-weight: normal;" & _
                                    "	padding: 3px;" & _
                                    "	border: 1px solid #696969;" & _
                                    "	background-color: #ffffff;" & _
                                    "	font-family:  Arial, Helvetica;" & _
                                    "	color: #000000;" & _
                                    "	font-size: 11pt;}" & _
                                    ".tbl tbody th{" & _
                                    "	font-weight: normal;" & _
                                    "	padding: 3px;" & _
                                    "	border: #000000 1px solid;" & _
                                    "	background-color: #d3d3d3;" & _
                                    "	font-family: Arial, Helvetica;" & _
                                    "	color: #000000;" & _
                                    "	text-align: left;" & _
                                    "	font-size: 11pt;}" & _
                                    ".tbl(caption){" & _
                                    "	background-color:#d3d2d3;" & _
                                    "	font-size: 13pt;" & _
                                    "	font-weight: bold;" & _
                                    "	border-width: 1px;" & _
                                    "	border-style: outset;" & _
                                    "	padding: 2px;" & _
                                    "	height: auto;" & _
                                    "	margin:0 auto;" & _
                                    "	text-align:center;" & _
                                    "	font-family:  Arial, Verdana;}" & _
                                    ".tbl thead td{border: #336699 1px solid;" & _
                                    "	padding: 3px;" & _
                                    "	font-weight: bold;" & _
                                    "	font-size: 11pt;" & _
                                    "	color: #336699;" & _
                                    "	font-family:  Arial, Helvetica;" & _
                                    "	background-color: #ffffff;" & _
                                    "	text-align: center;}" & _
                                    ".tbl thead th{border: #ffffff 1px solid;" & _
                                    "	font-size: 11pt;" & _
                                    "	color: #ffffff;	" & _
                                    "	font-family:  Arial, Helvetica;" & _
                                    "	background-color: #336699;" & _
                                    "	text-align: center;" & _
                                    "	font-weight:bold;" & _
                                    "	padding: 3px;}" & _
                                    ".tbl tfoot td{" & _
                                    "	border: 0px;" & _
                                    "	padding: 5px;" & _
                                    "	font-size: 10pt;" & _
                                    "	vertical-align: bottom;" & _
                                    "	font-family:  Arial, Helvetica;" & _
                                    "	height: 45px;" & _
                                    "	text-align: center;}")

            sb.Append("@page Section1" & _
                              "   {size:8.5in 11.0in; " & _
                              "   margin:1.0in 1.25in 1.0in 1.25in ; " & _
                              "   mso-header-margin:.5in; " & _
                              "   mso-footer: f1;" & _
                              "   mso-footer-margin:.5in; mso-paper-source:0;}" & _
                              " div.Section1" & _
                              "   {page:Section1;}" & _
                              "-->" & _
                             "</style></head>")
            sb.Append("<body lang=EN-US style='tab-interval:.5in'>" & _
                                            "<div class=Section1>" & _
                                            "<p style='color:red'><I> Documento generado el  " & DateTime.Now & "</I></p>")

            'Me.Opc_Rep = o_page_base.f_Campo_Boletin

            BL_RPT_BOL_MATERIAL.Campos_del_Reporte = Opc_Rep
            BL_RPT_BOL_MATERIAL.Todos_Los_Campos = False
            BL_RPT_BOL_ANALITICO.Campos_del_Reporte = Opc_Rep
            BL_RPT_BOL_ANALITICO.Todos_Los_Campos = False

            sb.Append(BL_RPT_BOL_MATERIAL.lst_para_boletin(BE_MATERIAL).ToString)
            sb.Append(BL_RPT_BOL_ANALITICO.lst_para_boletin(BE_ANALITICO).ToString)

            sb.Append("</div>")
            sb.Append("<div style='mso-element:footer' id=f1>" & _
                                           " <p class=MsoFooter>" & _
                                           " <span style='mso-tab-count:2'></span><span style='mso-field-code:"" PAGE ""'></span>" & _
                                           " </p></div>" & _
                                           "</body></html>")
            Response.Write(sb.ToString)
        Catch ex As Exception
            Dim tx_err As String = "Error"
        Finally
            o_page_base = Nothing
            BL_RPT_BOL_MATERIAL = Nothing
        End Try
    End Sub

 

End Class

