Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Partial Class frm_catalogo_reservar_material
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdnID_MATERIAL.Value = Request("ID_MATERIAL")
            hdnID_ANALITICO.Value = Request("ID_ANALITICO")
            hdnID_TIPO_MATERIAL.Value = Request("ID_TIPO_MATERIAL")
            hdnID_ADQUISICION.Value = Request("ID_ADQUISICION")
            p_Mensaje.Visible = False
            pCargaMaterial()
        End If
    End Sub

    Private Sub pCargaAdquisiciones()
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Dim ADQUISICION_COL As List(Of BE.BE_ADQUISICION)
        Try
            BE_ADQUISICION.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ADQUISICION_COL = BL_ADQUISICION.lst(BE_ADQUISICION)


            If ADQUISICION_COL.Count > 0 Then
                rpt_adqusiciones.DataSource = ADQUISICION_COL
                rpt_adqusiciones.DataBind()
            Else
                p_Mensaje.Visible = True
            End If

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try

    End Sub

    Private Sub pCargaMaterial()
        Dim BL_RPT_BOL_ANALITICO As New BL.BL_RPT_BOL_ANALITICO
        Dim BL_RPT_BOL_MATERIAL As New BL.BL_RPT_BOL_MATERIAL
        Try
            If hdnID_TIPO_MATERIAL.Value = "1" Or hdnID_TIPO_MATERIAL.Value = "2" Then
                div_material.InnerHtml = BL_RPT_BOL_MATERIAL.Material_Monografico(Dame_Entero(hdnID_MATERIAL.Value))
            ElseIf hdnID_TIPO_MATERIAL.Value = "5" Or hdnID_TIPO_MATERIAL.Value = "4" Then
                div_material.InnerHtml = BL_RPT_BOL_ANALITICO.Analisis_Publicacion_Periodica(Dame_Entero(hdnID_ANALITICO.Value))
            End If
            imgCARATULA.ImageUrl = "hdlCaratula.ashx?ID_MATERIAL=" & hdnID_MATERIAL.Value
            pCargaAdquisiciones()
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_RPT_BOL_ANALITICO.Dispose()
            BL_RPT_BOL_ANALITICO = Nothing
            BL_RPT_BOL_MATERIAL.Dispose()
            BL_RPT_BOL_MATERIAL = Nothing
        End Try
    End Sub

    Private Sub rpt_adqusiciones_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs) Handles rpt_adqusiciones.ItemCommand
        If e.CommandName = "RESERVAR" Then
            Response.Redirect("frm_catalogo_Login.aspx?ID_TIPO_MATERIAL=" & hdnID_TIPO_MATERIAL.Value & "&ID_MATERIAL=" & hdnID_MATERIAL.Value & "&ID_ANALITICO=" & hdnID_ANALITICO.Value & "&ID_ADQUISICION=" & hdnID_ADQUISICION.Value & "&id_ubicacion=" & e.CommandArgument.ToString)
        End If
    End Sub
End Class
