Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Imports System.Collections.Generic
Partial Class wf_seguimiento_compra
    Inherits PageBase
    Private Sub pActualizaControl()
        If hdnID_FORMA_ADQUISICION.Value = "1" Then
            If Me.Estado = Estado_Actualizacion.Editar Then
                liDONACION.Visible = False
                liCOMPRA.Attributes.Remove("href")
                liCOMPRA.Attributes.Add("href", "#")
            End If
        ElseIf hdnID_FORMA_ADQUISICION.Value = "2" Then
            trCOMPRA1.Visible = False
            trCOMPRA2.Visible = False
            trCOMPRA3.Visible = False
            trCOMPRA4.Visible = False
            trCOMPRA5.Visible = False
            trORDEN_COMPRA.Visible = False
            liCOMPRA.Attributes.Remove("class")
            liDONACION.Attributes.Add("class", "active")
            If Me.Estado = Estado_Actualizacion.Editar Then
                liCOMPRA.Visible = False
                liDONACION.Attributes.Remove("href")
                liDONACION.Attributes.Add("href", "#")
            End If
        End If
    End Sub
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_SEGUIMIENTO.Value = Dame_Texto(Request("ID_SEGUIMIENTO"))
            hdnID_FORMA_ADQUISICION.Value = Dame_Texto(Request("ID_FORMA_ADQUISICION"))
            pActualizaControl()
            getTipoDocumento(cboTIPO_DOCUMENTO)
            If Me.Estado = Estado_Actualizacion.Grabar Then
                btnAgregarMaterial.Visible = False
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                pCargarSeguimiento()
            End If
        Else
            If hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarSeguimientoDetalle()
            ElseIf hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaSeguimiento()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "ELIMINASEGUIMIENTODETALLE" Then
                hdnBANDERA.Value = ""
                pEliminaSeguimientoDetalle()
            End If
        End If
    End Sub
    Private Sub pCargarSeguimientoDetalle()
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Try
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            Dim SEGUIMIENTO_DETALL_COL As List(Of BE.BE_SEGUIMIENTO_DETALLE) = BL_SEGUIMIENTO_DETALLE.lst(BE_SEGUIMIENTO_DETALLE)

            rptSEGUIMIENTO_DETALLE.DataSource = SEGUIMIENTO_DETALL_COL
            rptSEGUIMIENTO_DETALLE.DataBind()
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
        End Try
    End Sub
    Private Sub pCargarSeguimiento()
        Dim BL_SEGUIMIENTO As New BL.BL_SEGUIMIENTO
        Dim SEGUIMIENTO As New BE.BE_SEGUIMIENTO
        Try
            SEGUIMIENTO.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            SEGUIMIENTO = BL_SEGUIMIENTO.id(SEGUIMIENTO)
            txtNU_MONTO.Value = Dame_Texto(SEGUIMIENTO.NU_MONTO)

            txtTX_DOCUMENTO.Value = SEGUIMIENTO.TX_DOCUMENTO

            If SEGUIMIENTO.FL_CAJA_CHICA = "1" And SEGUIMIENTO.ID_FORMA_ADQUISICION = 1 Then
                trORDEN_COMPRA.Visible = False
                chkCAJA_CHICA.Checked = True
            ElseIf SEGUIMIENTO.FL_CAJA_CHICA = "0" And SEGUIMIENTO.ID_FORMA_ADQUISICION = 1 Then
                trORDEN_COMPRA.Visible = True
                txtNU_ORDEN_COMPRA.Value = Dame_Texto(SEGUIMIENTO.NU_ORDEN_COMPRA)
                txtFE_ORDEN_COMPRA.Value = Fecha(SEGUIMIENTO.FE_ORDEN_COMPRA)
            End If


            cboTIPO_DOCUMENTO.Value = Dame_Texto(SEGUIMIENTO.ID_TIPO_DOCUMENTO)
            txtFE_DOCUMENTO.Value = Fecha(SEGUIMIENTO.FE_DOCUMENTO)
            txtTX_OBSERVACION.Value = SEGUIMIENTO.TX_OBSERVACION

            If SEGUIMIENTO.ID_EDITORIAL > 0 Then
                ulEDITORIAL.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, SEGUIMIENTO.ID_EDITORIAL.ToString, SEGUIMIENTO.TX_EDITORIAL)
            End If

            If SEGUIMIENTO.ID_DISTRIBUIDOR > 0 Then
                ulDISTRIBUIDOR.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, SEGUIMIENTO.ID_DISTRIBUIDOR.ToString, SEGUIMIENTO.TX_DISTRIBUIDOR)
            End If
            txtTX_FACTURA.Value = SEGUIMIENTO.TX_FACTURA
            txtFE_FACTURA.Value = Fecha(SEGUIMIENTO.FE_FACTURA)

            pCargarSeguimientoDetalle()
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO.Dispose()
            BL_SEGUIMIENTO = Nothing
            SEGUIMIENTO.Dispose()
            SEGUIMIENTO = Nothing
        End Try
    End Sub

    Private Sub pGrabaSeguimiento()
        If Dame_Entero(cboTIPO_DOCUMENTO.Value) = 0 Then Err("Por favor Tipo de Documento") : Exit Sub
        If Dame_Texto(txtTX_DOCUMENTO.Value) Is Nothing Then Err("Por favor Ingrese Número de Documento") : Exit Sub
        If Dame_Texto(txtFE_DOCUMENTO.Value) Is Nothing Then pError.InnerText = "Por favor Ingrese Fecha del Documento" : Exit Sub
        Dim BL_SEGUIMIENTO As New BL.BL_SEGUIMIENTO
        Dim BE_SEGUIMIENTO As New BE.BE_SEGUIMIENTO
        Try
            BE_SEGUIMIENTO.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            BE_SEGUIMIENTO.NU_ORDEN_COMPRA = Dame_Entero(txtNU_ORDEN_COMPRA.Value)
            BE_SEGUIMIENTO.FE_ORDEN_COMPRA = Fecha_BD(txtFE_ORDEN_COMPRA.Value)
            BE_SEGUIMIENTO.NU_MONTO = Dame_Double(txtNU_MONTO.Value)

            If hdnEDITORIAL.Value.Trim.Equals("") = False Then
                For Each ID_EDITORIAL As Integer In fItemsAutocomplete(hdnEDITORIAL)
                    BE_SEGUIMIENTO.ID_EDITORIAL = ID_EDITORIAL
                Next
            End If
            If hdnDISTRIBUIDOR.Value.Trim.Equals("") = False Then
                For Each ID_DISTRIBUIDOR As Integer In fItemsAutocomplete(hdnDISTRIBUIDOR)
                    BE_SEGUIMIENTO.ID_DISTRIBUIDOR = ID_DISTRIBUIDOR
                Next
            End If

            BE_SEGUIMIENTO.TX_DOCUMENTO = Dame_Texto(txtTX_DOCUMENTO.Value)
            BE_SEGUIMIENTO.FE_DOCUMENTO = Fecha_BD(txtFE_DOCUMENTO.Value)
            BE_SEGUIMIENTO.TX_OBSERVACION = Dame_Texto(txtTX_OBSERVACION.Value)
            BE_SEGUIMIENTO.TX_FACTURA = Dame_Texto(txtTX_FACTURA.Value)
            BE_SEGUIMIENTO.FE_FACTURA = Fecha_BD(txtFE_FACTURA.Value)
            BE_SEGUIMIENTO.ID_TIPO_DOCUMENTO = Dame_Entero(cboTIPO_DOCUMENTO.Value)
            BE_SEGUIMIENTO.FL_CAJA_CHICA = If(chkCAJA_CHICA.Checked = True, "1", "0")
            BE_SEGUIMIENTO.ID_FORMA_ADQUISICION = Dame_Entero(hdnID_FORMA_ADQUISICION.Value)
            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_SEGUIMIENTO.Value = Dame_Texto(BL_SEGUIMIENTO.ADD(BE_SEGUIMIENTO))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_SEGUIMIENTO.EDIT(BE_SEGUIMIENTO)
            End If
            pConfirmacion("wf_seguimiento_compra.aspx?estadoPag=2&ID_SEGUIMIENTO=" & hdnID_SEGUIMIENTO.Value & "&ID_FORMA_ADQUISICION=" & hdnID_FORMA_ADQUISICION.Value, "Se grabo el seguimiento", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO.Dispose()
            BL_SEGUIMIENTO = Nothing
            BE_SEGUIMIENTO.Dispose()
            BE_SEGUIMIENTO = Nothing
        End Try
    End Sub
    Protected Sub chkCAJA_CHICA_CheckedChanged(ByVal sender As Object, ByVal e As EventArgs) Handles chkCAJA_CHICA.CheckedChanged
        If chkCAJA_CHICA.Checked = True Then
            trORDEN_COMPRA.Visible = False
        Else
            trORDEN_COMPRA.Visible = True
        End If
    End Sub
    Private Sub rptSEGUIMIENTO_DETALLE_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs) Handles rptSEGUIMIENTO_DETALLE.ItemDataBound
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            'If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "FL_PREINGRESO")) = 0 Then
            '    CType(e.Item.FindControl("spaEDITAR"), HtmlGenericControl).Visible = False
            'End If
            If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_TIPO_MATERIAL")) = 1 Then
                CType(e.Item.FindControl("spaPERIODICIDAD"), HtmlGenericControl).Visible = False
            ElseIf Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_TIPO_MATERIAL")) = 3 Then
                CType(e.Item.FindControl("rptRECIBIR_MONOGRAFICO"), Repeater).Visible = False
            End If
        End If
    End Sub

    Private Sub pEliminaSeguimientoDetalle()
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Try
            Dim IL As IList = Me.hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(IL(0))
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = Dame_Entero(IL(1))
            BE_MATERIAL.ID_SEGUIMIENTO_DETALLE = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            BE_ADQUISICION.ID_SEGUIMIENTO = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO
            BE_ADQUISICION.ID_SEGUIMIENTO_DETALLE = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            hdnCODIGO.Value = ""
            BL_SEGUIMIENTO_DETALLE.DEL(BE_SEGUIMIENTO_DETALLE)
            BL_ADQUISICION.DEL_X_SEGUIMIENTO_DETALLE(BE_ADQUISICION)
            BL_MATERIAL.DEL_X_SEGUIMIENTO_DETALLE(BE_MATERIAL)
            pCargarSeguimientoDetalle()
            Msg("Se elimino el Detalle del Seguimiento y sus Libros")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Sub

    Public Function fCargarAdquisiciones(ByVal ID_SEGUIMIENTO As Integer, _
                                       ByVal ID_SEGUIMIENTO_DETALLE As Integer, _
                                        ByVal ID_TIPO_MATERIAL As Integer, _
                                       ByVal ID_MATERIAL As Integer, _
                                       ByVal NU_CANTIDAD_ORDENADA As Integer) As List(Of BE.BE_ADQUISICION)

        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_SEGUIMIENTO_DETALLE = ID_SEGUIMIENTO_DETALLE
            Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.lst_x_seguimiento_detalle(BE_ADQUISICION)
            If NU_CANTIDAD_ORDENADA > _RESULTADO.Count Then
                Dim qt_faltantes As Integer = NU_CANTIDAD_ORDENADA - _RESULTADO.Count
                Dim I As Integer = 0
                For I = 0 To qt_faltantes - 1
                    Dim _ITEM As New BE.BE_ADQUISICION
                    _ITEM.ID_SEGUIMIENTO = ID_SEGUIMIENTO
                    _ITEM.ID_SEGUIMIENTO_DETALLE = ID_SEGUIMIENTO_DETALLE
                    _ITEM.ID_MATERIAL = ID_MATERIAL
                    _ITEM.ID_TIPO_MATERIAL = ID_TIPO_MATERIAL

                    _RESULTADO.Add(_ITEM)
                Next
            End If
            '<a href="#" onclick="pAgregarAdquisicion(this,<%# Eval("ID_MATERIAL")%>,<%# Eval("ID_TIPO_MATERIAL")%>,0,<%# Eval("ID_SEGUIMIENTO")%>,<%# Eval("ID_SEGUIMIENTO_DETALLE")%>,1);"
            '                                                                       class="btnGrilla">
            '                                                                       <img src="images/ok32.png" alt="" />Recibir</a>

            Return _RESULTADO
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Function
    Public Sub rptRECIBIR_MONOGRAFICO_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs)
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            If Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_ADQUISICION")) > 0 Then
                CType(e.Item.FindControl("spaRECIBIDO"), HtmlGenericControl).InnerText = "Num " & Dame_Texto(DataBinder.Eval(e.Item.DataItem, "NU_ADQUISICION"))
            End If
        End If
    End Sub
End Class
