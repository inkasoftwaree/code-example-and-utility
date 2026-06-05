Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Partial Class wf_adquisicion_monografico
    Inherits PageBase
    ''' ---------------------------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento del Formulario el cual ejecuta funciones al realizar un refresco de la Pagina
    ''' </summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' ---------------------------------------------------------------------------------------------
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_ADQUISICION.Value = Dame_Texto(Request("ID_ADQUISICION"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            getFormaAdquisicion(cboFORMA_INGRESO)
            cboUBICACION.DataSource = getArea(cboUBICACION)
            ucEtiquetaMaterial1.fCargarMaterial(Dame_Entero(hdnID_MATERIAL.Value))
            If Me.Estado = Estado_Actualizacion.Grabar Then
                txtNU_ADQUISICION.Value = Dame_Texto(fNU_ADQUISICION)
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                pCargarAdquisicion()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarAdquisicion()
            End If
        End If
    End Sub
    Private Function fNU_ADQUISICION() As Integer
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Try
            Return BL_ADQUISICION.NU_ADQUISICION
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
        End Try
    End Function

    Private Sub pCargarAdquisicion()
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)
            BE_ADQUISICION = BL_ADQUISICION.ID(BE_ADQUISICION)

            txtNU_ADQUISICION.Value = Dame_Texto(BE_ADQUISICION.NU_ADQUISICION)
            cboFORMA_INGRESO.Value = Dame_Texto(BE_ADQUISICION.ID_FORMA_INGRESO)
            txtFE_ADQUISICION.Value = Fecha(BE_ADQUISICION.FE_ADQUISICION)
            txtTX_OBSERVACION.Value = Dame_Texto(BE_ADQUISICION.TX_OBSERVACION)
            hdnID_MATERIAL.Value = Dame_Texto(BE_ADQUISICION.ID_MATERIAL)
            hdnID_ADQUISICION.Value = Dame_Texto(BE_ADQUISICION.ID_ADQUISICION)
            cboUBICACION.Value = Dame_Texto(BE_ADQUISICION.ID_UBICACION)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub

    Private Sub pGrabarAdquisicion()
        If Dame_Entero(txtNU_ADQUISICION.Value) = 0 Then Exit Sub
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim BE_ADQUISICION As New BE_ADQUISICION
        Dim BE_MATERIAL As New BE_MATERIAL
        Dim BL_MATERIAL As New BL_MATERIAL
        Try
            BE_ADQUISICION.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_ADQUISICION.ID_TIPO_MATERIAL = 1
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)
            BE_ADQUISICION.ID_FORMA_INGRESO = Dame_Entero(cboFORMA_INGRESO.Value)
            BE_ADQUISICION.FE_ADQUISICION = Fecha_BD(txtFE_ADQUISICION.Value)
            BE_ADQUISICION.TX_OBSERVACION = Dame_Texto(txtTX_OBSERVACION.Value)
            BE_ADQUISICION.ID_UBICACION = Dame_Entero(cboUBICACION.Value)
            If Me.Estado = Estado_Actualizacion.Grabar Then
                BE_ADQUISICION.NU_ADQUISICION = fNU_ADQUISICION()
                hdnID_ADQUISICION.Value = Dame_Texto(BL_ADQUISICION.ADD(BE_ADQUISICION))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BE_ADQUISICION.NU_ADQUISICION = Dame_Entero(txtNU_ADQUISICION.Value)
                BL_ADQUISICION.EDIT(BE_ADQUISICION)
            End If
            pConfirmacion("wf_adquisicion_monografico.aspx?ID_ADQUISICION=" & hdnID_ADQUISICION.Value & "&ID_MATERIAL=" & hdnID_MATERIAL.Value & "&estadoPag=2", "Se grabo la Adquisición", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing

            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
        End Try
    End Sub


End Class
