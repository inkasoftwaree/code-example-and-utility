Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Imports UTILITARIO
Imports System.Collections.Generic
Partial Class wf_seguimiento_busqueda
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarSeguimientos(True)

            ElseIf hdnBANDERA.Value.Trim.ToUpper = "ELIMINASEGUIMIENTO" Then
                hdnBANDERA.Value = ""
                pEliminaSeguimiento()

            ElseIf hdnBANDERA.Value.Trim.ToUpper = "ELIMINAADQUISICION" Then
                hdnBANDERA.Value = ""
                pEliminaAdquisicion()
            End If
        End If
    End Sub

    Private Sub pEliminaAdquisicion()
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_ADQUISICION.DEL(BE_ADQUISICION)
            pCargarSeguimientos()
            Msg("Se Elimino la adquisición")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub

    Private Sub pEliminaSeguimiento()
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Dim BL_SEGUIMIENTO As New BL.BL_SEGUIMIENTO
        Dim SEGUIMIENTO As New BE.BE_SEGUIMIENTO
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim ADQUISICION As New BE.BE_ADQUISICION
        Try
            SEGUIMIENTO.ID_SEGUIMIENTO = Dame_Entero(hdnCODIGO.Value)
            BL_SEGUIMIENTO.DEL(SEGUIMIENTO)
            'Borra los registros del detalle
            SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(hdnCODIGO.Value)
            BL_SEGUIMIENTO_DETALLE.SEGUIMIENTO_DETALLE_DEL_X_SEGUIMIENTO(SEGUIMIENTO_DETALLE)
            'Borra los registros de la tabla adquisicion
            ADQUISICION.ID_SEGUIMIENTO = Dame_Entero(hdnCODIGO.Value)
            BL_ADQUISICION.DEL_X_SEGUIMIENTO(ADQUISICION)
            hdnCODIGO.Value = ""
            pCargarSeguimientos()
            Msg("Se elimino el Seguimiento, los Detalles del Seguimiento y sus libros")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO.Dispose()
            BL_SEGUIMIENTO = Nothing
            SEGUIMIENTO.Dispose()
            SEGUIMIENTO = Nothing
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            SEGUIMIENTO_DETALLE.Dispose()
            SEGUIMIENTO_DETALLE = Nothing
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            ADQUISICION.Dispose()
            ADQUISICION = Nothing
        End Try
    End Sub
    Private Sub pCargarSeguimientos(Optional ByVal FL_BUSCA As Boolean = False)
        Dim BL_SEGUIMIENTO As New BL.BL_SEGUIMIENTO
        Dim SEGUIMIENTO As New BE.BE_SEGUIMIENTO
        Try
            If chkTIPO_MATERIAL.Checked = True Then
                SEGUIMIENTO.ID_TIPO_MATERIAL = Dame_Entero(cboTIPO_MATERIAL.Value)
                cboTIPO_MATERIAL.Style.Remove("display")
            Else
                cboTIPO_MATERIAL.Style.Add("display", "none")
            End If
            If chkRANGO.Checked = True Then
                SEGUIMIENTO.ID_MATERIAL_INI = Dame_Entero(txt_rango_ini.Value)
                SEGUIMIENTO.ID_MATERIAL_FIN = Dame_Entero(txt_rango_fin.Value)
                divRANGO_CODIGO.Style.Remove("display")
            Else
                divRANGO_CODIGO.Style.Add("display", "none")
            End If
            If chkFECHA.Checked = True Then
                SEGUIMIENTO.FE_DOCUMENTO_INI = Fecha_BD(txtFeIni.Value)
                SEGUIMIENTO.FE_DOCUMENTO_FIN = Fecha_BD(txtFeFin.Value)
                divFECHA.Style.Remove("display")
            Else
                divFECHA.Style.Add("display", "none")
            End If

            Dim TX_BUSCA As String = fCambiaMayusculas(txtBUSCA.Value)

            If TX_BUSCA Is Nothing And (Dame_Texto(SEGUIMIENTO.FE_DOCUMENTO_INI) Is Nothing And Dame_Texto(SEGUIMIENTO.FE_DOCUMENTO_FIN) Is Nothing) And _
                SEGUIMIENTO.ID_MATERIAL_INI = 0 And SEGUIMIENTO.ID_MATERIAL_FIN = 0 Then
                Err("Ingrese algun criterio de busqueda")
                Exit Sub
            End If

            If cboOPCION.Value = "1" Then
                SEGUIMIENTO.TX_TITULO_MATERIAL = TX_BUSCA
            ElseIf cboOPCION.Value = "6" Then
                SEGUIMIENTO.TX_SIGNATURA_MATERIAL = TX_BUSCA
            End If

            Dim LST_SEGUIMIENTO As List(Of BE.BE_SEGUIMIENTO) = BL_SEGUIMIENTO.lst(SEGUIMIENTO)
            'If FL_BUSCA = True Then
            '    Pager1.CurrentPageIndex = 0
            '    LST_SEGUIMIENTO = BL_SEGUIMIENTO.lst(SEGUIMIENTO)
            '    Session("LST_SEGUIMIENTO") = fSerializar(Of BE.BE_SEGUIMIENTO)(LST_SEGUIMIENTO)
            'Else
            '    LST_SEGUIMIENTO = fDesSerializar(Of BE.BE_SEGUIMIENTO)(LST_SEGUIMIENTO, CType(Session("LST_SEGUIMIENTO"), String))
            'End If
            Pager1.bindDataWithPaging(rptSEGUIMIENTO, LST_SEGUIMIENTO)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO.Dispose()
            BL_SEGUIMIENTO = Nothing
            SEGUIMIENTO.Dispose()
            SEGUIMIENTO = Nothing
        End Try
    End Sub

    Public Function lst_detalle_seguimiento(ByVal ID_SEGUIMIENTO As Integer) As List(Of BE.BE_SEGUIMIENTO_DETALLE)
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Try
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = ID_SEGUIMIENTO
            Dim LST_SEGUIMIENTO_DETALLE As List(Of BE.BE_SEGUIMIENTO_DETALLE) = BL_SEGUIMIENTO_DETALLE.lst(BE_SEGUIMIENTO_DETALLE)
            'LST_SEGUIMIENTO.Sort(New Sorter(Of BE.BE_SEGUIMIENTO)("ID_PRESTAMO DESC"))
            Return LST_SEGUIMIENTO_DETALLE
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
        End Try
    End Function
    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarSeguimientos()
    End Sub
    Public Sub rptSEGUIMIENTO_DETALLE_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs)
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_TIPO_MATERIAL")).Equals(1) Then
                CType(e.Item.FindControl("spaPERIODICIDAD"), HtmlGenericControl).Visible = False
                If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "QT_ADQUISICIONES_RECIBIDAS")) < Dame_Entero(DataBinder.Eval(e.Item.DataItem, "NU_CANTIDAD_ORDENADA")) Then
                    CType(e.Item.FindControl("spaRECIBIR"), HtmlGenericControl).InnerHtml = "<div class='error'>faltan " & Dame_Entero(DataBinder.Eval(e.Item.DataItem, "NU_CANTIDAD_ORDENADA")) - Dame_Entero(DataBinder.Eval(e.Item.DataItem, "QT_ADQUISICIONES_RECIBIDAS")) & "</div>"
                Else
                    CType(e.Item.FindControl("spaRECIBIR"), HtmlGenericControl).InnerHtml = "<div class='ok'>Recibidos</div>"
                End If
            ElseIf Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_TIPO_MATERIAL")).Equals(3) Then
                CType(e.Item.FindControl("spaCANTIDAD"), HtmlGenericControl).Visible = False
            End If
        End If
    End Sub
End Class