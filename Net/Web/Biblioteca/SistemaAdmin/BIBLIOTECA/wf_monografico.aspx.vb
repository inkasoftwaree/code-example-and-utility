Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, BE, BL
Imports System.IO
Imports System.Text
Partial Class wf_monografico
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            EstadoPag(Request("estadoPag"))
            getTipoMaterial(cboTipoMedio)
            getIdioma(cboIDIOMA)
            If Dame_Entero(cboIDIOMA.Value).Equals(0) = False Then
                ulIDIOMA.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, cboIDIOMA.Value, cboIDIOMA.Items(cboIDIOMA.SelectedIndex).Text)
                cboIDIOMA.Value = "0"
            End If
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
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
        Dim BL_MATERIAL_AUTOR As New BL.BL_MATERIAL_AUTOR
        Dim MATERIAL_AUTOR As New BE.BE_MATERIAL_AUTOR
        Dim BL_MATERIAL_DESCRIPTOR As New BL.BL_MATERIAL_DESCRIPTOR
        Dim BL_MATERIAL_IDIOMA As New BL.BL_MATERIAL_IDIOMA
        Dim MATERIAL_DESCRIPTOR As New BE.BE_MATERIAL_DESCRIPTOR
        Dim MATERIAL_IDIOMA As New BE.BE_MATERIAL_IDIOMA
        Dim MATERIAL As New BE.BE_MATERIAL
        Try

            MATERIAL.ID_MATERIAL = Dame_Entero(Me.hdnID_MATERIAL.Value)
            MATERIAL = BL_MATERIAL.ID(MATERIAL)
            'If MATERIAL.SIG_FG_COLECCION = "1" Then
            '    chkCOLECCION.Checked = True
            '    txtSIG_PREFIJO.Style.Remove("display")
            '    txtSIG_PREFIJO.Style.Add("display", "block")
            '    spaPrefijo.InnerText = "a. Colección prefijo"
            '    txtSIG_PREFIJO.Value = MATERIAL.SIG_TX_PREFIJO
            'Else
            '    spaPrefijo.InnerText = "a. Colección"
            'End If

            'txtClasificacion.Value = MATERIAL.SIG_TX_CLASIFICACION
            'txtTX_NOTACION.Value = MATERIAL.SIG_TX_NOTACION_INTERNA
            'txtEdicionSignatura.Value = MATERIAL.SIG_TX_NUM_EDICION
            'txtAno.Value = MATERIAL.SIG_TX_ANO
            txtTX_TITULO.Value = MATERIAL.TX_TITULO_MATERIAL
            txtEdicion.Value = MATERIAL.TX_EDICION
            txtNumeroPaginas.Value = MATERIAL.DES_TX_PAGINA
            txtTomo.Value = MATERIAL.DES_TX_TOMO
            cboTipoMedio.Value = Dame_Texto(MATERIAL.DES_ID_TIPO_MEDIO)
            txtCiudad.Value = MATERIAL.PIE_TX_CIUDAD
            txtTX_EDITORIAL.Value = MATERIAL.TX_EDITORIAL

            If MATERIAL.PIE_ID_EDITORIAL > 0 Then
                ulEDITORIAL.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, MATERIAL.PIE_ID_EDITORIAL.ToString, MATERIAL.TX_EDITORIAL)
            End If

            txtAnoPieImprenta.Value = MATERIAL.PIE_TX_ANO
            txtTX_COLECCION.Value = MATERIAL.SER_TX_NOM_COLECCION
            txtNotasGenerales.Value = MATERIAL.TX_NOTACION_GENERAL
            txtTX_SERIE.Value = MATERIAL.SER_TX_SUBSERIE
            txtISBN.Value = MATERIAL.TX_ISBN
            txtISSN.Value = MATERIAL.TX_ISSN
            txtTX_RESUMEN.Value = MATERIAL.TX_RESUMEN


            'Cargar Autores
            MATERIAL_AUTOR.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_AUTOR)(BL_MATERIAL_AUTOR.lst(MATERIAL_AUTOR), "ID_AUTOR", "TX_AUTOR_MATERIAL")

            'Cargar Idiomas
            MATERIAL_IDIOMA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulIDIOMA.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_IDIOMA)(BL_MATERIAL_IDIOMA.lst(MATERIAL_IDIOMA), "ID_IDIOMA", "TX_IDIOMA")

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
            BL_MATERIAL_AUTOR.Dispose()
            BL_MATERIAL_AUTOR = Nothing
            MATERIAL_AUTOR.Dispose()
            MATERIAL_AUTOR = Nothing
            BL_MATERIAL_IDIOMA.Dispose()
            BL_MATERIAL_IDIOMA = Nothing
            MATERIAL_IDIOMA.Dispose()
            MATERIAL_IDIOMA = Nothing
            MATERIAL_DESCRIPTOR.Dispose()
            MATERIAL_DESCRIPTOR = Nothing
            BL_MATERIAL_DESCRIPTOR.Dispose()
            BL_MATERIAL_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabaMaterial()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim MATERIAL As New BE_MATERIAL
        'Dim BL_EDITORIAL As New BL_EDITORIAL
        'Dim BE_EDITORIAL As New BE_EDITORIAL
        Try
            MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            'If chkCOLECCION.Checked = True Then
            '    MATERIAL.SIG_FG_COLECCION = "1"
            '    MATERIAL.SIG_TX_PREFIJO = txtSIG_PREFIJO.Value
            'Else
            '    MATERIAL.SIG_FG_COLECCION = "0"
            'End If
            'MATERIAL.SIG_TX_CLASIFICACION = Dame_Texto(txtClasificacion.Value.ToString)
            'MATERIAL.SIG_TX_NOTACION_INTERNA = Dame_Texto(txtTX_NOTACION.Value.ToString)
            'MATERIAL.SIG_TX_NUM_EDICION = Dame_Texto(txtEdicionSignatura.Value)
            'MATERIAL.SIG_TX_ANO = Dame_Texto(txtANO.Value)
            MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(txtTX_TITULO.Value)
            MATERIAL.TX_EDICION = Dame_Texto(txtEdicion.Value.ToString)
            MATERIAL.DES_TX_PAGINA = Dame_Texto(txtNumeroPaginas.Value)
            MATERIAL.DES_TX_TOMO = Dame_Texto(txtTomo.Value.ToString)
            MATERIAL.DES_ID_TIPO_MEDIO = Dame_Entero(cboTipoMedio.Value)
            MATERIAL.PIE_TX_CIUDAD = Dame_Texto(txtCiudad.Value.ToString)

            If Not Dame_Texto(hdnEDITORIAL.Value) Is Nothing Then
                For Each EDITORIAL As Item In fItemsAutocomplete(hdnEDITORIAL)
                    MATERIAL.PIE_ID_EDITORIAL = EDITORIAL.CODIGO
                Next
            End If

            MATERIAL.PIE_TX_ANO = Dame_Texto(txtAnoPieImprenta.Value)
            MATERIAL.SER_TX_NOM_COLECCION = Dame_Texto(txtTX_COLECCION.Value)
            MATERIAL.SER_TX_SUBSERIE = Dame_Texto(txtTX_SERIE.Value)
            MATERIAL.TX_NOTACION_GENERAL = Dame_Texto(txtNotasGenerales.Value)
            MATERIAL.tx_isbn = Dame_Texto(txtISBN.Value)
            MATERIAL.tx_issn = Dame_Texto(txtISSN.Value)
            MATERIAL.TX_RESUMEN = Dame_Texto(txtTX_RESUMEN.Value)
          
            MATERIAL.ID_TIPO_MATERIAL = 1 'Tipo Monografico

            If Not Dame_Texto(hdnDESCRIPTOR.Value) Is Nothing Then
                For Each DESCRIPTOR As Item In fItemsAutocomplete(hdnDESCRIPTOR)
                    Dim _ITEM As New BE_MATERIAL_DESCRIPTOR
                    _ITEM.ID_DESCRIPTOR = DESCRIPTOR.CODIGO
                    MATERIAL.MATERIAL_DESCRIPTOR.Add(_ITEM)
                Next
            End If
            If Not Dame_Texto(hdnAUTOR.Value) Is Nothing Then
                For Each AUTOR As Item In fItemsAutocomplete(hdnAUTOR)
                    Dim _ITEM As New BE_MATERIAL_AUTOR
                    _ITEM.ID_AUTOR = AUTOR.CODIGO
                    MATERIAL.MATERIAL_AUTOR.Add(_ITEM)
                Next
            End If

            If Not Dame_Texto(hdnIDIOMA.Value) Is Nothing Then
                For Each IDIOMA As Item In fItemsAutocomplete(hdnIDIOMA)
                    Dim _ITEM As New BE_MATERIAL_IDIOMA
                    _ITEM.ID_IDIOMA = IDIOMA.CODIGO
                    MATERIAL.MATERIAL_IDIOMA.Add(_ITEM)
                Next
            End If

            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_MATERIAL.Value = Dame_Texto(BL_MATERIAL.ADD(MATERIAL))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_MATERIAL.EDIT(MATERIAL)
            End If
            'Response.Redirect("wf_monografico_preview.aspx?ID_MATERIAL=" & hdnID_MATERIAL.Value, False)
            pConfirmacion("wf_monografico_preview.aspx?ID_MATERIAL=" & hdnID_MATERIAL.Value, "Se actualizo el Libro", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            MATERIAL.Dispose()
            MATERIAL = Nothing
            'BL_EDITORIAL.Dispose()
            'BL_EDITORIAL = Nothing
            'EDITORIAL.Dispose()
            'EDITORIAL = Nothing
        End Try
    End Sub




End Class