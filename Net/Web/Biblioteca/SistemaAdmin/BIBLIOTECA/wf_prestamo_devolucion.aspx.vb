Option Strict On
Option Explicit On 
Imports System.Web.UI.WebControls
Imports UTILITARIO.Funciones
Partial Class wf_prestamo_devolucion
    Inherits PageBase

    Private Sub pCargarPrestamo()
        Dim BL_PRESTAMO As New BL.BL_PRESTAMO
        Dim BE_PRESTAMO As New BE.BE_PRESTAMO
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Try
            BE_PRESTAMO.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            BE_PRESTAMO = BL_PRESTAMO.ID(BE_PRESTAMO)

            BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            BE_PRESTAMO_DETALLE.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_PRESTAMO_DETALLE.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)

            BE_PRESTAMO_DETALLE = BL_PRESTAMO_DETALLE.ID(BE_PRESTAMO_DETALLE)

            lblFE_RESERVA.InnerText = Fecha(BE_PRESTAMO.FE_RESERVA)
            lblFE_PRESTAMO.InnerText = Fecha(BE_PRESTAMO.FE_PRESTAMO)
            lblFE_DEVOLUCION.InnerText = Fecha(BE_PRESTAMO_DETALLE.FE_DEVOLUCION)
            txtFE_DEVOLUCION_EFECTIVA.Value = Fecha(BE_PRESTAMO_DETALLE.FE_DEVOLUCION)
            ucEtiquetaMaterial1.fCargarMaterialXAdquisicion(Dame_Entero(hdnID_ADQUISICION.Value))
            lblCLIENTE.InnerText = BE_PRESTAMO.TX_NOMBRE & " " & BE_PRESTAMO.TX_APELLIDO_P & " " & BE_PRESTAMO.TX_APELLIDO_M
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO.Dispose()
            BL_PRESTAMO = Nothing
            BE_PRESTAMO.Dispose()
            BE_PRESTAMO = Nothing
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO_DETALLE.Dispose()
            BE_PRESTAMO_DETALLE = Nothing
        End Try
    End Sub
    Private Sub pDevolverLibroPrestado()
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Dim TX_MENSAJE As String = ""
        Try
            BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            BE_PRESTAMO_DETALLE.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_PRESTAMO_DETALLE.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)
            BE_PRESTAMO_DETALLE.FE_DEVOLUCION_EFECTIVA = Fecha_BD(txtFE_DEVOLUCION_EFECTIVA.Value)
            If chkRENOVAR.Checked = True Then
                BE_PRESTAMO_DETALLE.FE_DEVOLUCION = Fecha_BD(txtFE_DEVOLUCION.Value)
                BE_PRESTAMO_DETALLE.FL_RENOVACION = 1
                TX_MENSAJE = "Se Renovo el Material"
            Else
                TX_MENSAJE = "Se Devolvio el Material"
            End If
            BL_PRESTAMO_DETALLE.DEVOLVER(BE_PRESTAMO_DETALLE)
            pConfirmacion("", TX_MENSAJE, "DEVUELVELIBRO", True)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO_DETALLE.Dispose()
            BE_PRESTAMO_DETALLE = Nothing
        End Try
    End Sub


    Private Sub Page_Load1(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            hdnID_PRESTAMO.Value = Dame_Texto(Request("ID_PRESTAMO"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            hdnID_ADQUISICION.Value = Dame_Texto(Request("ID_ADQUISICION"))
            pCargarPrestamo()
        Else
            If hdnBANDERA.Value = "DEVOLVERPRESTAMO" Then
                hdnBANDERA.Value = ""
                pDevolverLibroPrestado()
                'ElseIf hdn_bandera.Value = "ACTUALIZOPRESTAMO" Then
                '    hdn_bandera.Value = ""
                '    p_Cancela_Devolucion()
            End If
        End If
    End Sub
End Class


