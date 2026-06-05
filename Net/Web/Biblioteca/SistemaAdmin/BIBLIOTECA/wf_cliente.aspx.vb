Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones
Imports UTILITARIO, BE, BL
Partial Class wf_cliente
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
            hdnID_CLIENTE.Value = Dame_Texto(Request("ID_CLIENTE"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarCliente()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarCliente()
            End If
        End If
    End Sub

    Private Sub pCargarCliente()
        Dim BL_CLIENTE As New BL_CLIENTE
        Dim BE_CLIENTE As New BE_CLIENTE
        Try
            BE_CLIENTE.ID_CLIENTE = Dame_Entero(hdnID_CLIENTE.Value)
            BE_CLIENTE = BL_CLIENTE.id(BE_CLIENTE)
            lblID_CLIENTE.InnerText = Dame_Texto(BE_CLIENTE.ID_CLIENTE)
            txtTX_NOMBRE.Value = Dame_Texto(BE_CLIENTE.TX_NOMBRE)
            txtTX_APELLIDO_P.Value = Dame_Texto(BE_CLIENTE.TX_APELLIDO_P)
            txtTX_APELLIDO_M.Value = Dame_Texto(BE_CLIENTE.TX_APELLIDO_M)
            txtFE_NACIMIENTO.Value = Fecha(BE_CLIENTE.FE_NACIMIENTO)
            txtTX_EMAIL.Value = Dame_Texto(BE_CLIENTE.TX_EMAIL)
            txtTX_TELEFONO_PERSONAL.Value = Dame_Texto(BE_CLIENTE.TX_TELEFONO_PERSONAL)
            txtTX_MOVIL_PERSONAL.Value = Dame_Texto(BE_CLIENTE.TX_MOVIL_PERSONAL)
            txtTX_DIRECCION.Value = Dame_Texto(BE_CLIENTE.TX_DIRECCION)
            txtTX_IDENTIDAD.Value = Dame_Texto(BE_CLIENTE.ID_IDENTIDAD)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
        End Try
    End Sub

    Private Sub pGrabarCliente()
        If txtTX_NOMBRE.Value.Trim.Equals("") Then Err("Por favor Ingrese Nombre del Cliente") : Exit Sub
        Dim BL_CLIENTE As New BL_CLIENTE
        Dim BE_CLIENTE As New BE_CLIENTE
        Try
            BE_CLIENTE.ID_CLIENTE = Dame_Entero(hdnID_CLIENTE.Value)
            BE_CLIENTE.ID_TIPO_CLIENTE = 1
            BE_CLIENTE.TX_NOMBRE = Dame_Texto(txtTX_NOMBRE.Value)
            BE_CLIENTE.TX_APELLIDO_P = Dame_Texto(txtTX_APELLIDO_P.Value)
            BE_CLIENTE.TX_APELLIDO_M = Dame_Texto(txtTX_APELLIDO_M.Value)
            BE_CLIENTE.FE_NACIMIENTO = Fecha_BD(txtFE_NACIMIENTO.Value)
            BE_CLIENTE.TX_EMAIL = Dame_Texto(txtTX_EMAIL.Value)
            BE_CLIENTE.TX_TELEFONO_PERSONAL = Dame_Texto(txtTX_TELEFONO_PERSONAL.Value)
            BE_CLIENTE.TX_MOVIL_PERSONAL = Dame_Texto(txtTX_MOVIL_PERSONAL.Value)
            BE_CLIENTE.TX_DIRECCION = Dame_Texto(txtTX_DIRECCION.Value)
            BE_CLIENTE.ID_IDENTIDAD = Dame_Texto(txtTX_IDENTIDAD.Value)
            BE_CLIENTE.TX_USUARIO = Nothing
            BE_CLIENTE.ID_AREA = 1
            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_CLIENTE.Value = Dame_Texto(BL_CLIENTE.ADD(BE_CLIENTE))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_CLIENTE.EDIT(BE_CLIENTE)
            End If
            pConfirmacion("wf_cliente.aspx?ID_CLIENTE=" & hdnID_CLIENTE.Value & "&estadoPag=2", "Se grabo el Cliente", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
        End Try
    End Sub
End Class
