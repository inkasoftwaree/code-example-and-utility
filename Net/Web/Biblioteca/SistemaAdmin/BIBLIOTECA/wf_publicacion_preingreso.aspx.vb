Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Partial Class wf_publicacion_preingreso
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            EstadoPag(Request("estadoPag"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            hdnID_SEGUIMIENTO.Value = Dame_Texto(Request("ID_SEGUIMIENTO"))
            hdnID_SEGUIMIENTO_DETALLE.Value = Dame_Texto(Request("ID_SEGUIMIENTO_DETALLE"))
            getTipoPeriodicidad(cboAPARICION)
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarMaterial()
                liBUSCAR.Visible = False
                liMATERIAL_MONOGRAFICO.Visible = False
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
        Dim MATERIAL As New BE.BE_MATERIAL
        Try
            If Estado = Estado_Actualizacion.Editar Then
                MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
                MATERIAL = BL_MATERIAL.ID(MATERIAL)
                txtTX_TITULO.Value = MATERIAL.TX_TITULO_MATERIAL
                cboAPARICION.Value = MATERIAL.ID_PERIODO.ToString
                If MATERIAL.PUB_PERIODICA_ID_EDITOR > 0 Then
                    ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, MATERIAL.PUB_PERIODICA_ID_EDITOR.ToString, MATERIAL.PUB_PERIODICA_TX_EDITOR)
                End If
            End If
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            MATERIAL.Dispose()
            MATERIAL = Nothing
        End Try
    End Sub

    Private Sub pGrabaMaterial()
        If Dame_Texto(txtTX_TITULO.Value) Is Nothing Then Err("Por favor ingrese el Titulo del Material") : Exit Sub
        If Dame_Entero(cboAPARICION.Value) = 0 Then Err("Por favor ingrese la Perioricidad de la Publicacion Periodica") : Exit Sub
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Try
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = Dame_Entero(hdnID_SEGUIMIENTO_DETALLE.Value)
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            BE_SEGUIMIENTO_DETALLE.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(txtTX_TITULO.Value)
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_TIPO_MATERIAL = 3 'Tipo Monografico
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_PERIODO = Dame_Entero(cboAPARICION.Value)
            BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA = -1
            If Not Dame_Texto(hdnAUTOR.Value) Is Nothing Then
                For Each ID_AUTOR As Integer In fItemsAutocomplete(hdnAUTOR)
                    BE_SEGUIMIENTO_DETALLE.MATERIAL.PUB_PERIODICA_ID_EDITOR = ID_AUTOR
                Next
            End If
            If Estado = Estado_Actualizacion.Grabar Then
                BE_SEGUIMIENTO_DETALLE = BL_SEGUIMIENTO_DETALLE.Agregar_Pre_Ingreso(BE_SEGUIMIENTO_DETALLE)
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BE_SEGUIMIENTO_DETALLE = BL_SEGUIMIENTO_DETALLE.Editar_Pre_Ingreso(BE_SEGUIMIENTO_DETALLE)
            End If
            pConfirmacion("wf_publicacion_preingreso.aspx?ID_MATERIAL=" & BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL & "&ID_SEGUIMIENTO=" & BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO & "&ID_SEGUIMIENTO_DETALLE=" & BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE & "&estadoPag=2", "Se registro la Publicación Periodica", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            BE_SEGUIMIENTO_DETALLE.Dispose()
            BE_SEGUIMIENTO_DETALLE = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
        End Try
    End Sub



End Class
