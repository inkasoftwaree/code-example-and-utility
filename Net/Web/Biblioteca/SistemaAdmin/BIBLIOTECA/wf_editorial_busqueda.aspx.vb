Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_editorial_busqueda
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then

        Else
            If hdnBANDERA.Value.Trim.ToUpper = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminaEditorial()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarEditorial(True)
            ElseIf hdnBANDERA.Value = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pCambiaEstadoEditorial()
            End If
        End If
    End Sub
    Private Sub pCambiaEstadoEditorial()
        Dim BL_EDITORIAL As New BL.BL_EDITORIAL
        Dim BE_EDITORIAL As New BE.BE_EDITORIAL
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_EDITORIAL.ID_EDITORIAL = Dame_Entero(IL_ESTADO(0))
            BE_EDITORIAL.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_EDITORIAL.EDIT_EST(BE_EDITORIAL)
            pCargarEditorial()
            Msg("Se modifico el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
        End Try
    End Sub
    Private Sub pEliminaEditorial()
        Dim BL_EDITORIAL As New BL.BL_EDITORIAL
        Dim BE_EDITORIAL As New BE.BE_EDITORIAL
        Try
            BE_EDITORIAL.ID_EDITORIAL = Dame_Entero(hdnCODIGO.Value)
            BL_EDITORIAL.DEL(BE_EDITORIAL)
            pCargarEditorial()
            Msg("Se elimino la editorial")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
        End Try
    End Sub
    Private Sub pCargarEditorial(Optional ByVal FL_BUSCA As Boolean = False)
        'If Dame_Texto(txtTX_EDITORIAL.Value) Is Nothing Then Err("Ingrese Nombre de la Editorial")
        'If Err() Then Exit Sub
        Dim BL_EDITORIAL As New BL_EDITORIAL
        Dim BE_EDITORIAL As New BE_EDITORIAL(True)
        Try
            BE_EDITORIAL.TX_EDITORIAL = fCambiaMayusculas(txtTX_EDITORIAL.Value)
            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
            End If
            Pager1.bindDataWithPaging(rptEDITORIAL, BL_EDITORIAL.lst(BE_EDITORIAL))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
        End Try
    End Sub

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarEditorial()
    End Sub
End Class

