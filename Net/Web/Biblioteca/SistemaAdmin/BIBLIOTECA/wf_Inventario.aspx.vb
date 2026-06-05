Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE
Imports System.Text
Partial Class wf_Inventario
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            cboTIPO_MATERIAL.Items.Add(New ListItem(fMenSeleccionar, "0"))
            cboTIPO_MATERIAL.Items.Add(New ListItem("Libro", "1"))
            cboTIPO_MATERIAL.Items.Add(New ListItem("Publicación Periodica", "3"))
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pExportarInventario()
            End If
        End If
    End Sub

    Private Sub pExportarInventario()
        Dim BE_MATERIAL As New BE_MATERIAL

        cboTIPO_MATERIAL.Style.Remove("display")
        If chkTIPO_MATERIAL.Checked = True Then
            BE_MATERIAL.ID_TIPO_MATERIAL = Dame_Entero(cboTIPO_MATERIAL.Value)
            cboTIPO_MATERIAL.Style.Add("display", "block")
        Else
            cboTIPO_MATERIAL.Style.Add("display", "none")
        End If

        divRANGO_CODIGO.Style.Remove("display")
        If chkRANGO.Checked = True Then
            BE_MATERIAL.ID_MATERIAL_INICIAL = Dame_Entero(txt_rango_ini.Value)
            BE_MATERIAL.ID_MATERIAL_FINAL = Dame_Entero(txt_rango_fin.Value)
            divRANGO_CODIGO.Style.Add("display", "block")
        Else
            divRANGO_CODIGO.Style.Add("display", "none")
        End If

        divFECHA_INGRESO.Style.Remove("display")
        If chkFECHA_INGRESO.Checked = True Then
            BE_MATERIAL.FE_INICIAL = Fecha_BD(txtFE_INGRESO_INICIAL.Value)
            BE_MATERIAL.FE_FINAL = Fecha_BD(txtFE_INGRESO_FINAL.Value)
            divFECHA_INGRESO.Style.Add("display", "block")
        Else
            divFECHA_INGRESO.Style.Add("display", "none")
        End If
        If chkVER_ADQUISICIONES.Checked = True Then
            BE_MATERIAL.FL_VER_ADQUISICIONES = True
        End If
        Session("CRITERIO_INVENTARIO") = fSerializar(Of BE_MATERIAL)(BE_MATERIAL)
        Dim sb As New System.Text.StringBuilder
        sb.Append("<script language=JavaScript>")
        sb.Append("pMostrarInventario();")
        sb.Append("</script>")
        Dim js As String = sb.ToString()
        If Not ClientScript.IsClientScriptBlockRegistered("pMostrarInventario") Then
            ClientScript.RegisterClientScriptBlock(Form.GetType, "pMostrarInventario", js)
        End If
    End Sub

  

End Class

