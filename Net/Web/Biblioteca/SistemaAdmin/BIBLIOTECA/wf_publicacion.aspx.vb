Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Partial Class wf_publicacion
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            EstadoPag(Request("estadoPag"))
            Me.hdnID_MATERIAL.Value = Request("ID_MATERIAL").ToString
            getTipoPeriodicidad(cboAPARICION)
           
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarMaterial()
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
        Dim BL_MATERIAL_DESCRIPTOR As New BL.BL_MATERIAL_DESCRIPTOR
        Dim MATERIAL_DESCRIPTOR As New BE.BE_MATERIAL_DESCRIPTOR
        Try
            If Estado = Estado_Actualizacion.Editar Then
                MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
                MATERIAL = BL_MATERIAL.ID(MATERIAL)
                txtTX_TITULO.Value = MATERIAL.TX_TITULO_MATERIAL
                cboAPARICION.Value = Dame_Texto(MATERIAL.ID_PERIODICIDAD)


                If MATERIAL.PUB_PERIODICA_ID_EDITOR > 0 Then
                    ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, MATERIAL.PUB_PERIODICA_ID_EDITOR.ToString, MATERIAL.PUB_PERIODICA_TX_EDITOR)
                End If

                txtISSN.Value = MATERIAL.tx_issn
                txtTX_LUGAR.Value = MATERIAL.PIE_TX_CIUDAD

            End If

            'Cargar Descriptores
            MATERIAL_DESCRIPTOR.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulDESCRIPTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_DESCRIPTOR)(BL_MATERIAL_DESCRIPTOR.lst(MATERIAL_DESCRIPTOR), "ID_DESCRIPTOR", "TX_DESCRIPTOR")


        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            MATERIAL.Dispose()
            MATERIAL = Nothing
            BL_MATERIAL_DESCRIPTOR.Dispose()
            BL_MATERIAL_DESCRIPTOR = Nothing
            MATERIAL_DESCRIPTOR.Dispose()
            MATERIAL_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabaMaterial()
        Dim BL_MATERIAL_CTRL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Try
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(txtTX_TITULO.Value)
            BE_MATERIAL.ID_PERIODICIDAD = Dame_Entero(cboAPARICION.Value)
            If hdnAUTOR.Value.Trim.Equals("") = False Then
                For Each AUTOR As Item In fItemsAutocomplete(hdnAUTOR)
                    BE_MATERIAL.PUB_PERIODICA_ID_EDITOR = AUTOR.CODIGO
                Next
            End If
            BE_MATERIAL.tx_issn = Dame_Texto(txtISSN.Value)
            BE_MATERIAL.PIE_TX_CIUDAD = Dame_Texto(txtTX_LUGAR.Value)
            If Not Dame_Texto(hdnDESCRIPTOR.Value) Is Nothing Then
                For Each DESCRIPTOR As Item In fItemsAutocomplete(hdnDESCRIPTOR)
                    Dim _ITEM As New BE.BE_MATERIAL_DESCRIPTOR
                    _ITEM.ID_DESCRIPTOR = DESCRIPTOR.CODIGO
                    BE_MATERIAL.MATERIAL_DESCRIPTOR.Add(_ITEM)
                Next
            End If

            BE_MATERIAL.ID_TIPO_MATERIAL = 3 'Tipo Articulo

            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_MATERIAL.Value = Dame_Texto(BL_MATERIAL_CTRL.ADD(BE_MATERIAL))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_MATERIAL_CTRL.EDIT(BE_MATERIAL)
            End If
            Response.Redirect("wf_publicacion_preview.aspx?ID_MATERIAL=" & hdnID_MATERIAL.Value & "&ID_TIPO_MATERIAL=3&estadoPag=2", False)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL_CTRL.Dispose()
            BL_MATERIAL_CTRL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Sub



End Class
