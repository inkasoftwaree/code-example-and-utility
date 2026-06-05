Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones
Partial Class wf_prestamo
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            ucBuscarMaterial1.ADQUISICIONES = eADQUISICIONES.eMATERIALES_CON_ADQUISICIONES
            ucBuscarMaterial1.TIPO_SELECCION = eSELECCION.eSELECCIONAR_ADQUISICION
            EstadoPag(Request("estadoPag"))
            hdnID_PRESTAMO.Value = CType(Request("ID_PRESTAMO"), String)
            txtFE_PRESTAMO.Value = Date.Now.ToString("dd/MM/yyyy")
            If Estado = Estado_Actualizacion.Grabar Then
                capTITULO.InnerText = "Nuevo Prestamo"
            ElseIf Estado = Estado_Actualizacion.Editar Then
                capTITULO.InnerText = " Editar Prestamo"
                pCargarPrestamo()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarPrestamo()
                'ElseIf hdnBANDERA.Value = "ELIMINARLIBRO" Then
                '    hdnBANDERA.Value = ""
                '    pEliminarLibroSeleccionado()
            End If
        End If
    End Sub

    Private Sub pCargarPrestamo()
        Dim BL_PRESTAMO As New BL.BL_PRESTAMO
        Dim BE_PRESTAMO As New BE.BE_PRESTAMO
        Dim BL_PRESTAMO_DETALLE As New BL.BL_PRESTAMO_DETALLE
        Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
        Try
            BE_PRESTAMO.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            BE_PRESTAMO = BL_PRESTAMO.ID(BE_PRESTAMO)
            BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            Dim _RESULTADO As List(Of BE.BE_PRESTAMO_DETALLE) = BL_PRESTAMO_DETALLE.LST_X_PRESTAMO(BE_PRESTAMO_DETALLE)
            hdnMATERIALES_JSON.Value = fSerializar(Of BE.BE_PRESTAMO_DETALLE)(_RESULTADO)
            hdnID_TIPO_PRESTAMO.Value = Dame_Texto(BE_PRESTAMO.ID_TIPO_PRESTAMO)
            txtFE_PRESTAMO.Value = Fecha(BE_PRESTAMO.FE_PRESTAMO)
            'lblFE_RESERVA.InnerText = Fecha(BE_PRESTAMO.FE_RESERVA)


            rptMATERIAL.DataSource = _RESULTADO
            rptMATERIAL.DataBind()

            Dim FL_BLOQUEAR_ As Boolean = False
            For Each _ITEM As BE.BE_PRESTAMO_DETALLE In _RESULTADO
                If Not Dame_Texto(_ITEM.FE_DEVOLUCION_EFECTIVA) Is Nothing Then
                    FL_BLOQUEAR_ = True
                End If
            Next

            If BE_PRESTAMO.ID_CLIENTE > 0 Then
                ulCLIENTE.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, Dame_Texto(BE_PRESTAMO.ID_CLIENTE), BE_PRESTAMO.TX_NOMBRE & " " & BE_PRESTAMO.TX_APELLIDO_P & " " & BE_PRESTAMO.TX_APELLIDO_M, FL_BLOQUEAR_)
            End If

            If FL_BLOQUEAR_ = True Then
                txtFE_PRESTAMO.Disabled = True
                txtTX_CLIENTE.Visible = False
                ucBuscarMaterial1.Visible = False
            End If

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

    Private Sub pGrabarPrestamo()
        If Dame_Texto(hdnMATERIALES_JSON.Value) Is Nothing Then Err("Ingrese material")
        If Dame_Texto(txtFE_PRESTAMO.Value) Is Nothing Then Err("Ingrese Fecha de Prestamo")
        If Dame_Texto(hdnCLIENTE.Value) Is Nothing Then Err("Ingrese Usuario")
        If Err() Then Exit Sub
        Dim BL_PRESTAMO As New BL.BL_PRESTAMO
        Dim BE_PRESTAMO As New BE.BE_PRESTAMO
        Try
            BE_PRESTAMO.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
            For Each CLIENTE As Item In fItemsAutocomplete(hdnCLIENTE)
                BE_PRESTAMO.ID_CLIENTE = CLIENTE.CODIGO
            Next
            BE_PRESTAMO.ID_TIPO_PRESTAMO = 1
            BE_PRESTAMO.FE_PRESTAMO = Fecha_BD(txtFE_PRESTAMO.Value)
            Dim _RESULTADO As List(Of BE.BE_PRESTAMO_DETALLE) = fActualizar()
            For Each _ITEM As BE.BE_PRESTAMO_DETALLE In _RESULTADO
                Dim BE_PRESTAMO_DETALLE As New BE.BE_PRESTAMO_DETALLE
                BE_PRESTAMO_DETALLE.ID_PRESTAMO = Dame_Entero(hdnID_PRESTAMO.Value)
                BE_PRESTAMO_DETALLE.ID_MATERIAL = _ITEM.ID_MATERIAL
                BE_PRESTAMO_DETALLE.ID_TIPO_MATERIAL = _ITEM.ID_TIPO_MATERIAL
                BE_PRESTAMO_DETALLE.ID_ADQUISICION = _ITEM.ID_ADQUISICION
                BE_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO = _ITEM.ID_ADQUISICION
                BE_PRESTAMO_DETALLE.FE_DEVOLUCION = _ITEM.FE_DEVOLUCION
                BE_PRESTAMO.COL_PRESTAMO_DETALLE.Add(BE_PRESTAMO_DETALLE)
            Next
            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_PRESTAMO.Value = Dame_Texto(BL_PRESTAMO.ADD(BE_PRESTAMO))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_PRESTAMO.EDIT(BE_PRESTAMO)
            End If

            pConfirmacion("wf_prestamo.aspx?estadoPag=2&ID_PRESTAMO=" & hdnID_PRESTAMO.Value.ToString, "Se grabo el Prestamo", "AGREGAPRESTAMO")

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PRESTAMO.Dispose()
            BL_PRESTAMO = Nothing
        End Try
    End Sub

    Private Sub pCargarMaterialesXAdquisicion(ByVal LST_PRESTAMO_DETALLE As List(Of BE.BE_PRESTAMO_DETALLE))
        rptMATERIAL.DataSource = LST_PRESTAMO_DETALLE
        rptMATERIAL.DataBind()
    End Sub

    Private Sub ucBuscarMaterial1_eAdquisicionSeleccionado(ByVal BE_MATERIAL As BE.BE_MATERIAL) Handles ucBuscarMaterial1.eAdquisicionSeleccionado
        Dim _RESULTADO As List(Of BE.BE_PRESTAMO_DETALLE) = fActualizar()
        Dim ID_ADQUISICION As Integer = BE_MATERIAL.ID_ADQUISICION
        Dim BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE = _RESULTADO.Find(Function(c As BE.BE_PRESTAMO_DETALLE) c.ID_ADQUISICION = ID_ADQUISICION)
        If BE_PRESTAMO_DETALLE Is Nothing Then
            Dim _ITEM As New BE.BE_PRESTAMO_DETALLE
            _ITEM.ID_ADQUISICION = BE_MATERIAL.ID_ADQUISICION
            _ITEM.ID_MATERIAL = BE_MATERIAL.ID_MATERIAL
            _ITEM.ID_TIPO_MATERIAL = BE_MATERIAL.ID_TIPO_MATERIAL
            _ITEM.FE_DEVOLUCION = Date.Now.AddDays(5).ToString("yyyyMMdd")
            _RESULTADO.Add(_ITEM)
            hdnMATERIALES_JSON.Value = fSerializar(Of BE.BE_PRESTAMO_DETALLE)(_RESULTADO)
            pCargarMaterialesXAdquisicion(_RESULTADO)
        Else
            Err("Material ya fue ingresado")
        End If
    End Sub


    Private Function fActualizar() As List(Of BE.BE_PRESTAMO_DETALLE)
        Dim _RESULTADO As New List(Of BE.BE_PRESTAMO_DETALLE)
        If Not Dame_Texto(hdnMATERIALES_JSON.Value) Is Nothing Then
            _RESULTADO = fDesSerializar(Of BE.BE_PRESTAMO_DETALLE)(_RESULTADO, hdnMATERIALES_JSON.Value)
        End If
        For Each e As RepeaterItem In rptMATERIAL.Items
            Dim ID_ADQUISICION As Integer = Dame_Entero(CType(e.FindControl("hdnID_ADQUISICION"), HtmlInputHidden).Value)
            Dim txtFE_DEVOLUCION As HtmlInputText = CType(e.FindControl("txtFE_DEVOLUCION"), HtmlInputText)
            Dim FE_DEVOLUCION As String = Fecha_BD(txtFE_DEVOLUCION.Value)
            Dim _ITEM As BE.BE_PRESTAMO_DETALLE = _RESULTADO.Find(Function(c As BE.BE_PRESTAMO_DETALLE) c.ID_ADQUISICION = ID_ADQUISICION)
            If Not _ITEM Is Nothing Then
                _ITEM.FE_DEVOLUCION = FE_DEVOLUCION
            End If
        Next
        Return _RESULTADO
    End Function

    Private Sub rptMATERIAL_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs) Handles rptMATERIAL.ItemDataBound
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            If Not Dame_Texto(DataBinder.Eval(e.Item.DataItem, "FE_DEVOLUCION_EFECTIVA")) Is Nothing Then
                CType(e.Item.FindControl("txtFE_DEVOLUCION"), HtmlInputText).Disabled = True ' .Attributes.Add("disabled", "true")
            End If
        End If
    End Sub
End Class

