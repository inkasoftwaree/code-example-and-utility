Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO
Imports UTILITARIO.Funciones, BL, BE
Partial Class wf_fuente_busqueda
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdnBANDERA.Value = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaFuente()
            ElseIf hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarFuente(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoFuente()
            End If
        End If
    End Sub
    Private Sub pEliminaFuente()
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.ID_FUENTE = Dame_Entero(hdnCODIGO.Value)
            BL_FUENTE.DEL(BE_FUENTE)
            pCargarFuente()
            Msg("Se elimino la Fuente")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub
    Private Sub pCargarFuente(Optional ByVal FL_BUSCA As Boolean = False)
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.TX_FUENTE = fCambiaMayusculas(txtTX_FUENTE.Value)
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptFUENTE, BL_FUENTE.LST(BE_FUENTE))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub
    Private Sub pCambiaEstadoFuente()
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_FUENTE.ID_FUENTE = Dame_Entero(IL_ESTADO(0))
            BE_FUENTE.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_FUENTE.EDIT_EST(BE_FUENTE)
            pCargarFuente()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub
    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarFuente()
    End Sub
End Class

