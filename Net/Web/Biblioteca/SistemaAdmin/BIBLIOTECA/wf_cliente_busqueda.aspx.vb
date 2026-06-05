Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO, UTILITARIO.Funciones, BE, BL
Partial Class wf_cliente_busqueda
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaCliente()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarCliente(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoCliente()
            End If
        End If
    End Sub
    Private Sub pCambiaEstadoCliente()
        Dim BL_CLIENTE As New BL_CLIENTE
        Dim BE_CLIENTE As New BE_CLIENTE
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_CLIENTE.ID_CLIENTE = Dame_Entero(IL_ESTADO(0))
            BE_CLIENTE.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_CLIENTE.EDIT_EST(BE_CLIENTE)
            pCargarCliente()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
        End Try
    End Sub
    Private Sub pEliminaCliente()
        Dim BL_CLIENTE As New BL_CLIENTE
        Dim BE_CLIENTE As New BE_CLIENTE
        Try
            BE_CLIENTE.ID_CLIENTE = CType(hdnCODIGO.Value, Integer)
            hdnCODIGO.Value = ""
            BL_CLIENTE.DEL(BE_CLIENTE)
            pCargarCliente()
            Msg("Se elimino el Cliente")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
        End Try
    End Sub

    Private Sub pCargarCliente(Optional ByVal FL_BUSCA As Boolean = False)
        'If Dame_Texto(txtTX_CLIENTE.Value) Is Nothing Then Err("Ingrese nombre del Cliente")
        'If Err() Then Exit Sub
        Dim BL_CLIENTE As New BL_CLIENTE
        Dim BE_CLIENTE As New BE_CLIENTE
        Try
            BE_CLIENTE.TX_NOMBRE = fCambiaMayusculas(txtTX_CLIENTE.Value)
            Dim _RESULTADO As List(Of BE.BE_CLIENTE) = BL_CLIENTE.lst(BE_CLIENTE)
            _RESULTADO.Sort(New Sorter(Of BE.BE_CLIENTE)("TX_APELLIDO_P ASC"))
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptCLIENTE, _RESULTADO)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CLIENTE.Dispose()
            BL_CLIENTE = Nothing
            BE_CLIENTE.Dispose()
            BE_CLIENTE = Nothing
        End Try
    End Sub
  
    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarCliente()
    End Sub
End Class

