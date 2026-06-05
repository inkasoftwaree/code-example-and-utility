Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Partial Class wf_monografico_preingreso
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            EstadoPag(Request("estadoPag"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            hdnID_SEGUIMIENTO.Value = Dame_Texto(Request("ID_SEGUIMIENTO"))
            hdnID_SEGUIMIENTO_DETALLE.Value = Dame_Texto(Request("ID_SEGUIMIENTO_DETALLE"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarMaterial()
                liBUSCAR.Visible = False
                liPUBLICACION_PERIDODICA.Visible = False
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaMaterial()
            End If
        End If
    End Sub

    Private Sub pCargarMaterial()
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BL_MATERIAL_AUTOR As New BL.BL_MATERIAL_AUTOR
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_MATERIAL_AUTOR As New BE.BE_MATERIAL_AUTOR
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Try
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL = BL_MATERIAL.ID(BE_SEGUIMIENTO_DETALLE.MATERIAL)
            txtTX_TITULO.Value = BE_SEGUIMIENTO_DETALLE.MATERIAL.TX_TITULO_MATERIAL
            'Cargar Autores
            BE_MATERIAL_AUTOR.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_AUTOR)(BL_MATERIAL_AUTOR.lst(BE_MATERIAL_AUTOR), "ID_AUTOR", "TX_AUTOR_MATERIAL")
            'Carga Seguimiento Detalle
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = Dame_Entero(hdnID_SEGUIMIENTO_DETALLE.Value)
            BE_SEGUIMIENTO_DETALLE = BL_SEGUIMIENTO_DETALLE.id(BE_SEGUIMIENTO_DETALLE)
            txtNU_CANTIDAD_ORDENADA.Value = Dame_Texto(BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BL_MATERIAL_AUTOR.Dispose()
            BL_MATERIAL_AUTOR = Nothing
            BE_MATERIAL_AUTOR.Dispose()
            BE_MATERIAL_AUTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabaMaterial()
        If Dame_Texto(txtTX_TITULO.Value) Is Nothing Then Err("Por favor ingrese el Titulo del Material") : Exit Sub
        If Dame_Texto(hdnAUTOR.Value) Is Nothing Then Err("Por favor ingrese el Autor del Material") : Exit Sub
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Try
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = Dame_Entero(hdnID_SEGUIMIENTO_DETALLE.Value)
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            BE_SEGUIMIENTO_DETALLE.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA = Dame_Entero(txtNU_CANTIDAD_ORDENADA.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(txtTX_TITULO.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_TIPO_MATERIAL = 1 'Tipo Monografico
            If Not Dame_Texto(hdnAUTOR.Value) Is Nothing Then
                For Each ID_AUTOR As Integer In fItemsAutocomplete(hdnAUTOR)
                    Dim _ITEM As New BE.BE_MATERIAL_AUTOR
                    _ITEM.ID_AUTOR = ID_AUTOR
                    BE_SEGUIMIENTO_DETALLE.MATERIAL.MATERIAL_AUTOR.Add(_ITEM)
                Next
            End If
            If Estado = Estado_Actualizacion.Grabar Then
                BE_SEGUIMIENTO_DETALLE = BL_SEGUIMIENTO_DETALLE.Agregar_Pre_Ingreso(BE_SEGUIMIENTO_DETALLE)
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BE_SEGUIMIENTO_DETALLE = BL_SEGUIMIENTO_DETALLE.Editar_Pre_Ingreso(BE_SEGUIMIENTO_DETALLE)
            End If
            pConfirmacion("wf_monografico_preingreso.aspx?ID_MATERIAL=" & BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL & "&ID_SEGUIMIENTO=" & BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO & "&ID_SEGUIMIENTO_DETALLE=" & BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE & "&estadoPag=2", "Se registro el Material", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
        End Try
    End Sub




End Class
