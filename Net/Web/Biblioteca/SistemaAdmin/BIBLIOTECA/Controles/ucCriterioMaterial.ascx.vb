Option Explicit On
Option Strict On
Imports System.Collections.Generic
Imports BE, BL, UTILITARIO.Funciones
Partial Public Class ucCriterioMaterial
    Inherits System.Web.UI.UserControl
    Public Event eError(ByVal ex As Exception)
    Public Event eErrorMensaje(ByVal TX_MENSAJE As String)
    Public Event eBuscar(ByVal BE_MATERIAL As BE_MATERIAL, ByVal BE_ANALITICO As BE_ANALITICO, ByVal FL_BUSCA As Boolean)
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            txtFeIni.Value = Date.Now.ToString("dd/MM/yyyy")
            txtFeFin.Value = Date.Now.ToString("dd/MM/yyyy")
            Dim pBase As New PageBase
            cboUBICACION.DataSource = pBase.getArea()
            cboUBICACION.DataTextField = "TX_TIPO"
            cboUBICACION.DataValueField = "ID_TIPO"
            cboUBICACION.DataBind()
        Else
            If hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarCriterios(True)
            End If
        End If
    End Sub
    Public Sub pOcultarAnalisis()
        trANALISIS.Visible = False
    End Sub
    Public Sub pCargarCriterios(ByVal FL_BUSCA As Boolean)
        Dim MATERIAL As New BE_MATERIAL(True)
        Dim ANALITICO As New BE_ANALITICO(True)
        Dim FL_MATERIAL As Boolean = False
        Dim FL_ANALITICO As Boolean = False
        Try

            cboTIPO_MATERIAL.Style.Remove("display")
            If chkTIPO_MATERIAL.Checked = True Then
                MATERIAL.ID_TIPO_MATERIAL = Dame_Entero(cboTIPO_MATERIAL.Value)
                cboTIPO_MATERIAL.Style.Add("display", "block")
            Else
                cboTIPO_MATERIAL.Style.Add("display", "none")
            End If

            cboTIPO_ANALISIS.Style.Remove("display")
            If chkTIPO_ANALISIS.Checked = True Then
                ANALITICO.ID_TIPO_MATERIAL = Dame_Entero(cboTIPO_ANALISIS.Value)
                cboTIPO_ANALISIS.Style.Add("display", "block")
            Else
                cboTIPO_ANALISIS.Style.Add("display", "none")
            End If


            If chkTIPO_MATERIAL.Checked = True And chkTIPO_ANALISIS.Checked = False Then
                ANALITICO.ID_TIPO_MATERIAL = 1000
            ElseIf chkTIPO_MATERIAL.Checked = False And chkTIPO_ANALISIS.Checked = True Then
                MATERIAL.ID_TIPO_MATERIAL = 1000
            End If

            divRANGO_CODIGO.Style.Remove("display")
            If chkRANGO.Checked = True Then
                MATERIAL.ID_MATERIAL_INICIAL = Dame_Entero(txt_rango_ini.Value)
                MATERIAL.ID_MATERIAL_FINAL = Dame_Entero(txt_rango_fin.Value)
                ANALITICO.ID_MATERIAL_INICIAL = Dame_Entero(txt_rango_ini.Value)
                ANALITICO.ID_MATERIAL_FINAL = Dame_Entero(txt_rango_fin.Value)
                divRANGO_CODIGO.Style.Add("display", "block")
            Else
                divRANGO_CODIGO.Style.Add("display", "none")
            End If

            cboUBICACION.Style.Remove("display")
            If chkUBICACION.Checked = True Then
                MATERIAL.ID_UBICACION = Dame_Entero(cboUBICACION.Value)
                cboUBICACION.Style.Add("display", "block")
            Else
                cboUBICACION.Style.Add("display", "none")
            End If

            divFECHA.Style.Remove("display")
            If chkFECHA.Checked = True Then
                MATERIAL.FE_INICIAL = Fecha_BD(txtFeIni.Value)
                MATERIAL.FE_FINAL = Fecha_BD(txtFeFin.Value)
                ANALITICO.FE_INICIAL = Fecha_BD(txtFeIni.Value)
                ANALITICO.FE_FINAL = Fecha_BD(txtFeFin.Value)
                FL_MATERIAL = True
                FL_ANALITICO = True
                divFECHA.Style.Add("display", "block")
            Else
                divFECHA.Style.Add("display", "none")
            End If

            Dim TX_BUSCA As String = fCambiaMayusculas(txtBUSCA.Value)

            If TX_BUSCA Is Nothing And _
               (Dame_Texto(MATERIAL.FE_INICIAL) Is Nothing And Dame_Texto(MATERIAL.FE_FINAL) Is Nothing) And _
                MATERIAL.ID_MATERIAL_INICIAL = 0 And _
                MATERIAL.ID_MATERIAL_FINAL = 0 And _
                (Dame_Texto(ANALITICO.FE_INICIAL) Is Nothing And Dame_Texto(ANALITICO.FE_FINAL) Is Nothing And MATERIAL.ID_DESCRIPTOR = 0 And MATERIAL.ID_AUTOR = 0) And _
                ANALITICO.ID_MATERIAL_INICIAL = 0 And _
                ANALITICO.ID_MATERIAL_FINAL = 0 And _
                ANALITICO.ID_DESCRIPTOR = 0 And _
                ANALITICO.ID_AUTOR = 0 Then
                RaiseEvent eErrorMensaje("Ingrese algun criterio de busqueda")
                Exit Sub
            End If

            If cboOPCION.SelectedIndex = 0 Then
                MATERIAL.TX_TITULO_MATERIAL = TX_BUSCA
                ANALITICO.TX_TITULO_ANALITICO = TX_BUSCA
                FL_MATERIAL = True
                FL_ANALITICO = True
            ElseIf cboOPCION.SelectedIndex = 1 Then
                MATERIAL.TX_AUTOR_MATERIAL = TX_BUSCA
                ANALITICO.TX_AUTOR_ANALITICO = TX_BUSCA
                FL_MATERIAL = True
                FL_ANALITICO = True
            ElseIf cboOPCION.SelectedIndex = 2 Then
                MATERIAL.TX_DESCRIPTOR = TX_BUSCA
                ANALITICO.TX_DESCRIPTOR = TX_BUSCA
                FL_MATERIAL = True
                FL_ANALITICO = True
            ElseIf cboOPCION.SelectedIndex = 3 Then
                MATERIAL.PIE_TX_CIUDAD = TX_BUSCA
                FL_MATERIAL = True
            ElseIf cboOPCION.SelectedIndex = 4 Then
                MATERIAL.TX_EDITORIAL = TX_BUSCA
                FL_MATERIAL = True
            ElseIf cboOPCION.SelectedIndex = 5 Then
                MATERIAL.TX_SIGNATURA_BUSQUEDA = TX_BUSCA
                FL_MATERIAL = True
            ElseIf cboOPCION.SelectedIndex = 6 Then
                MATERIAL.TX_TODOS = TX_BUSCA
                ANALITICO.TX_TODOS = TX_BUSCA
                FL_MATERIAL = True
                FL_ANALITICO = True
            End If

            If FL_MATERIAL = False Then
                MATERIAL = Nothing
            End If

            If FL_ANALITICO = False Then
                ANALITICO = Nothing
            End If


            If FL_MATERIAL = False And FL_ANALITICO = False Then
                RaiseEvent eErrorMensaje("Ingrese algun criterio en el campo criterio")
                Exit Sub
            End If

            Dim IL As New List(Of Object)
            IL.Add(fSerializar(Of BE_MATERIAL)(MATERIAL))
            IL.Add(fSerializar(Of BE_ANALITICO)(ANALITICO))
            Session("ucCriterioMaterial") = IL


            RaiseEvent eBuscar(MATERIAL, ANALITICO, FL_BUSCA)



        Catch ex As Exception
            RaiseEvent eError(ex)
        End Try

    End Sub

End Class
