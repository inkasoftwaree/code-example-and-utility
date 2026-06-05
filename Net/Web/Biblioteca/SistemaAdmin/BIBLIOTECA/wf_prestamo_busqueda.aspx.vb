Option Strict On
Option Explicit On 
Imports UTILITARIO, UTILITARIO.Funciones, BE, BL
Imports System.Collections.Generic
Partial Class wf_prestamo_busqueda
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then

        Else
            If hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarPrestamos(True)
            ElseIf hdnBANDERA.Value = "ELIMINARLIBROPRESTADO" Then
                hdnBANDERA.Value = ""
                pEliminarLibroPrestado()
            ElseIf hdnBANDERA.Value = "ANULARLIBROPRESTADO" Then
                hdnBANDERA.Value = ""
                pAnularLibroPrestado()
            ElseIf hdnBANDERA.Value = "AGREGAPRESTAMO" Then
                hdnBANDERA.Value = ""
                pCargarPrestamos(, True)
            ElseIf hdnBANDERA.Value = "DEVUELVELIBRO" Then
                hdnBANDERA.Value = ""
                pCargarPrestamos(, True)
            ElseIf hdnBANDERA.Value = "BORRARMATERIAL" Then
                hdnBANDERA.Value = ""
                pBorrarMaterial()
            End If
        End If
    End Sub

    Private Sub pBorrarMaterial()
        ucEtiquetaMaterial2.pOcultar()
        hdnID_MATERIAL.Value = "0"
    End Sub

    Private Sub pCargarPrestamos(Optional ByVal FL_BUSCA As Boolean = False, Optional ByVal FL_ACTUALIZA As Boolean = False)
        Dim BL_PRESTAMO As New BL_PRESTAMO
        Dim BE_PRESTAMO As New BE_PRESTAMO
        Dim PRESTAMO_COL As New List(Of BE_PRESTAMO)
        Try
            If FL_BUSCA = True And FL_ACTUALIZA = False Then
                BE_PRESTAMO.ID_TIPO_PRESTAMO = Dame_Entero(cboTIPO_PRESTAMO.Value)
                ulCLIENTE.InnerHtml = ""
                For Each CLIENTE As Item In fItemsAutocomplete(hdnCLIENTE, True)
                    BE_PRESTAMO.ID_CLIENTE = CLIENTE.CODIGO
                    ulCLIENTE.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, Dame_Texto(CLIENTE.CODIGO), CLIENTE.TEXTO)
                Next

                BE_PRESTAMO.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)


                divFechaPrestamo.Style.Remove("display")
                If chkFECHA.Checked = True Then
                    BE_PRESTAMO.FE_INICIAL = Fecha_BD(txtFE_PRESTAMO_INICIO.Value)
                    BE_PRESTAMO.FE_FINAL = Fecha_BD(txtFE_PRESTAMO_FINAL.Value)
                    divFechaPrestamo.Style.Add("display", "block")
                Else
                    divFechaPrestamo.Style.Add("display", "none")
                End If

                hdnCRITERIO.Value = fSerializar(Of BE_PRESTAMO)(BE_PRESTAMO)
            ElseIf FL_BUSCA = False And FL_ACTUALIZA = True Then
                BE_PRESTAMO = fDesSerializar(Of BE.BE_PRESTAMO)(BE_PRESTAMO, hdnCRITERIO.Value)
            End If

            If FL_BUSCA = True Or FL_ACTUALIZA = True Then
                Pager1.CurrentPageIndex = 0
                PRESTAMO_COL = BL_PRESTAMO.LST(BE_PRESTAMO)
                PRESTAMO_COL.Sort(New Sorter(Of BE.BE_PRESTAMO)("FE_PRESTAMO DESC"))
                Session("PRESTAMO_COL") = fSerializar(Of BE.BE_PRESTAMO)(PRESTAMO_COL)
            Else
                PRESTAMO_COL = fDesSerializar(Of BE.BE_PRESTAMO)(PRESTAMO_COL, CType(Session("PRESTAMO_COL"), String))
            End If

            Pager1.bindDataWithPaging(rptPRESTAMO, PRESTAMO_COL)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO.Dispose()
            BL_PRESTAMO = Nothing
            BE_PRESTAMO.Dispose()
            BE_PRESTAMO = Nothing
        End Try
    End Sub

    Public Function fPrestamoDetalle(ByVal ID_PRESTAMO As Integer) As List(Of BE.BE_PRESTAMO_DETALLE)
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Try
            BE_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO
            Dim _RESULTADO As List(Of BE.BE_PRESTAMO_DETALLE) = BL_PRESTAMO_DETALLE.LST_X_PRESTAMO(BE_PRESTAMO_DETALLE)
            Return _RESULTADO
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO_DETALLE.Dispose()
            BE_PRESTAMO_DETALLE = Nothing
        End Try
    End Function

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarPrestamos()
    End Sub

    Public Sub rptMATERIAL_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs)
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            If Not Dame_Texto(DataBinder.Eval(e.Item.DataItem, "FE_DEVOLUCION_EFECTIVA")) Is Nothing Then
                CType(e.Item.FindControl("spaOPCIONES"), HtmlGenericControl).InnerHtml = ""
                CType(e.Item.FindControl("spaDEVOLVER"), HtmlGenericControl).InnerHtml = ""
            End If
            If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_EST_REG")) = 0 Then
                CType(e.Item.FindControl("spaOPCIONES"), HtmlGenericControl).InnerHtml = "<div class=pregunta>Anulado</div>"
                CType(e.Item.FindControl("spaDEVOLVER"), HtmlGenericControl).InnerHtml = ""
            End If
        End If
    End Sub
    Private Sub pAnularLibroPrestado()
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Try
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(IL(0))
            BE_PRESTAMO_DETALLE.ID_MATERIAL = Dame_Entero(IL(1))
            BE_PRESTAMO_DETALLE.ID_ADQUISICION = Dame_Entero(IL(2))
            hdnCODIGO.Value = ""
            BL_PRESTAMO_DETALLE.ANULAR(BE_PRESTAMO_DETALLE)
            pCargarPrestamos(, True)
            Msg("Se Anulo el Libro")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO_DETALLE.Dispose()
            BE_PRESTAMO_DETALLE = Nothing
        End Try
    End Sub

    Private Sub pEliminarLibroPrestado()
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Try
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(IL(0))
            BE_PRESTAMO_DETALLE.ID_MATERIAL = Dame_Entero(IL(1))
            BE_PRESTAMO_DETALLE.ID_ADQUISICION = Dame_Entero(IL(2))
            hdnCODIGO.Value = ""
            BL_PRESTAMO_DETALLE.DEL(BE_PRESTAMO_DETALLE)
            pCargarPrestamos(, True)
            Msg("Se elimino el Libro")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO_DETALLE.Dispose()
            BL_PRESTAMO_DETALLE = Nothing
            BE_PRESTAMO_DETALLE.Dispose()
            BE_PRESTAMO_DETALLE = Nothing
        End Try
    End Sub

    Private Sub rptPRESTAMO_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs) Handles rptPRESTAMO.ItemDataBound
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "QT_PRESTAMOS_ACTIVOS")) = 0 Then
                CType(e.Item.FindControl("spaEDITA"), HtmlGenericControl).InnerHtml = ""
            End If
        End If
    End Sub

    Private Sub ucBuscarMaterial1_eMateriaSeleccionado(ByVal BE_MATERIAL As BE.BE_MATERIAL) Handles ucBuscarMaterial1.eMateriaSeleccionado
        ucEtiquetaMaterial2.ID_MATERIAL = BE_MATERIAL.ID_MATERIAL
        hdnID_MATERIAL.Value = Dame_Texto(BE_MATERIAL.ID_MATERIAL)
    End Sub
End Class

