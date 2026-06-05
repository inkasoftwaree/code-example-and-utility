Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, BL, BE, UTILITARIO
Imports System.IO, System.Collections.Generic
Imports System.Text
Partial Class wf_articulo
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            EstadoPag(Request("estadoPag"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            getSeccion(cboSECCION)
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarMaterial()
            Else
                trArchivoAdjunto.Visible = False
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaMaterial()
            End If
        End If
    End Sub
    Private Function fCargarFuente(ByVal ID_FUENTE As Integer) As BE_FUENTE
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.ID_FUENTE = ID_FUENTE
            BE_FUENTE = BL_FUENTE.ID(BE_FUENTE)
            ' spaFUENTE.InnerHtml = ""
            'txtTX_FUENTE.Value = BE_FUENTE.TX_FUENTE
            'txtTX_URL.Value = BE_FUENTE.TX_URL
            'cboFUENTE.Value = Dame_Texto(BE_FUENTE.ID_TIPO_FUENTE)
            Return BE_FUENTE
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
        End Try
    End Function
    Private Sub pCargarMaterial()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BL_MATERIAL_AUTOR As New BL_MATERIAL_AUTOR
        Dim MATERIAL_AUTOR As New BE_MATERIAL_AUTOR
        Dim BL_MATERIAL_DESCRIPTOR As New BL_MATERIAL_DESCRIPTOR
        Dim MATERIAL_DESCRIPTOR As New BE_MATERIAL_DESCRIPTOR
        Dim MATERIAL As New BE_MATERIAL
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Try
            MATERIAL.ID_MATERIAL = Dame_Entero(Me.hdnID_MATERIAL.Value)
            MATERIAL = BL_MATERIAL.ID(MATERIAL)

            txtTX_TITULO.Value = MATERIAL.TX_TITULO_MATERIAL
            txtNU_PAGINA_INI.Value = Dame_Texto(MATERIAL.NU_PAGINA_INICIAL)
            txtNU_PAGINA_fin.Value = Dame_Texto(MATERIAL.NU_PAGINA_FINAL)

            txtCiudad.Value = MATERIAL.PIE_TX_CIUDAD
            txtTX_EDITORIAL.Value = MATERIAL.TX_EDITORIAL

            cboSECCION.Value = Dame_Texto(MATERIAL.ID_SECCION)
            txtTX_URL.Value = MATERIAL.TX_URL
            txtFE_PUBLICACION.Value = Fecha(MATERIAL.FE_PUBLICACION)

            Dim BE_FUENTE As BE_FUENTE = fCargarFuente(MATERIAL.ID_FUENTE)
            If MATERIAL.ID_FUENTE > 0 Then
                ulFUENTE.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, MATERIAL.ID_FUENTE.ToString, BE_FUENTE.TX_FUENTE, , "pBorrarFuente")
                spaFUENTE.InnerHtml = "<table class=tblform><tr><th>Tipo fuente</th><td>" & BE_FUENTE.TX_TIPO_FUENTE & "</td></tr><tr><th>Web</th><td>" & BE_FUENTE.TX_URL & "</td></tr></table>"
            End If


            If MATERIAL.PIE_ID_EDITORIAL > 0 Then
                ulEDITORIAL.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, MATERIAL.PIE_ID_EDITORIAL.ToString, MATERIAL.TX_EDITORIAL)
            End If

            txtAnoPieImprenta.Value = MATERIAL.PIE_TX_ANO
            txtTX_RESUMEN.Value = MATERIAL.TX_RESUMEN


            'Cargar Autores
            MATERIAL_AUTOR.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_AUTOR)(BL_MATERIAL_AUTOR.lst(MATERIAL_AUTOR), "ID_AUTOR", "TX_AUTOR_MATERIAL")

            'Cargar Descriptores
            MATERIAL_DESCRIPTOR.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ulDESCRIPTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_MATERIAL_DESCRIPTOR)(BL_MATERIAL_DESCRIPTOR.lst(MATERIAL_DESCRIPTOR), "ID_DESCRIPTOR", "TX_DESCRIPTOR")

            'Cargar Caratula
            BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_CARATULA = BL_CARATULA.ID(BE_CARATULA)
            ucCargarArchivo1.FL_EXISTE = BE_CARATULA.FL_EXISTE
            ucCargarArchivo1.TX_NOMBRE_ARCHIVO = BE_CARATULA.TX_NOMBRE_ARCHIVO
            ucCargarArchivo1.TX_FORMATO = BE_CARATULA.TX_FORMATO
            ucCargarArchivo1.TX_URL = "hdlCaratula.ashx?ID_MATERIAL=" & hdnID_MATERIAL.Value
            ucCargarArchivo1.pVerArchivo()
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
            MATERIAL_DESCRIPTOR.Dispose()
            MATERIAL_DESCRIPTOR = Nothing
            BL_MATERIAL_DESCRIPTOR.Dispose()
            BL_MATERIAL_DESCRIPTOR = Nothing
            BL_CARATULA.Dispose()
            BL_CARATULA = Nothing
            BE_CARATULA = Nothing
        End Try
    End Sub

    Private Sub pGrabaMaterial()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BE_MATERIAL As New BE_MATERIAL
        'Dim BL_EDITORIAL As New BL_EDITORIAL
        'Dim BE_EDITORIAL As New BE_EDITORIAL
        Try
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(txtTX_TITULO.Value)
            BE_MATERIAL.PIE_TX_CIUDAD = Dame_Texto(txtCiudad.Value.ToString)

            If Not Dame_Texto(hdnEDITORIAL.Value) Is Nothing Then
                For Each EDITORIAL As Item In fItemsAutocomplete(hdnEDITORIAL)
                    BE_MATERIAL.PIE_ID_EDITORIAL = EDITORIAL.CODIGO
                Next
            End If

            If Not Dame_Texto(hdnFUENTE.Value) Is Nothing Then
                For Each FUENTE As Item In fItemsAutocomplete(hdnFUENTE)
                    BE_MATERIAL.ID_FUENTE = FUENTE.CODIGO
                Next
            End If

            BE_MATERIAL.PIE_TX_ANO = Dame_Texto(txtAnoPieImprenta.Value)
            BE_MATERIAL.TX_RESUMEN = Dame_Texto(txtTX_RESUMEN.Value)

            BE_MATERIAL.ID_TIPO_MATERIAL = 2 'Tipo Articulo

            If Not Dame_Texto(hdnDESCRIPTOR.Value) Is Nothing Then
                For Each DESCRIPTOR As Item In fItemsAutocomplete(hdnDESCRIPTOR)
                    Dim _ITEM As New BE_MATERIAL_DESCRIPTOR
                    _ITEM.ID_DESCRIPTOR = DESCRIPTOR.CODIGO
                    BE_MATERIAL.MATERIAL_DESCRIPTOR.Add(_ITEM)
                Next
            End If
            If Not Dame_Texto(hdnAUTOR.Value) Is Nothing Then
                For Each AUTOR As Item In fItemsAutocomplete(hdnAUTOR)
                    Dim _ITEM As New BE_MATERIAL_AUTOR
                    _ITEM.ID_AUTOR = AUTOR.CODIGO
                    BE_MATERIAL.MATERIAL_AUTOR.Add(_ITEM)
                Next
            End If

            BE_MATERIAL.ID_SECCION = Dame_Entero(cboSECCION.Value)
            BE_MATERIAL.FE_PUBLICACION = Fecha_BD(txtFE_PUBLICACION.Value)
            BE_MATERIAL.TX_URL = txtTX_URL.Value

            BE_MATERIAL.NU_PAGINA_INICIAL = Dame_Entero(txtNU_PAGINA_INI.Value)
            BE_MATERIAL.NU_PAGINA_FINAL = Dame_Entero(txtNU_PAGINA_fin.Value)

            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_MATERIAL.Value = Dame_Texto(BL_MATERIAL.ADD(BE_MATERIAL))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_MATERIAL.EDIT(BE_MATERIAL)
            End If
            pConfirmacion("wf_articulo.aspx?estadoPag=2&ID_MATERIAL=" & hdnID_MATERIAL.Value, "Se actualizo el Articulo ", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            'BL_EDITORIAL.Dispose()
            'BL_EDITORIAL = Nothing
            'BE_EDITORIAL.Dispose()
            'BE_EDITORIAL = Nothing
        End Try
    End Sub


    'Private Sub ucCargarArchivo1_eCargaArchivo(ByVal BI_ARCHIVO() As Byte, ByVal TX_FORMATO_ As String, ByVal TX_NOMBRE_ARCHIVO_ As String) Handles ucCargarArchivo1.eCargaArchivo
    '    Dim BL_CARATULA As New BL_CARATULA
    '    Dim BE_CARATULA As New BE_CARATULA
    '    Try
    '        BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
    '        BE_CARATULA.ID_TIPO_MATERIAL = 2
    '        BE_CARATULA.BL_ARCHIVO = BI_ARCHIVO
    '        BE_CARATULA.TX_FORMATO = TX_FORMATO_
    '        BE_CARATULA.TX_NOMBRE_ARCHIVO = TX_NOMBRE_ARCHIVO_
    '        BL_CARATULA.ADD(BE_CARATULA)
    '        pCargarMaterial()
    '        Msg("Se Cargo el Archivo")
    '    Catch ex As Exception
    '        ShowErrorMessage(ex)
    '    Finally
    '        BL_CARATULA = Nothing
    '        BE_CARATULA = Nothing
    '    End Try
    'End Sub

    Private Sub ucCargarArchivo1_eEliminaImagen() Handles ucCargarArchivo1.eEliminaImagen
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Try
            BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BL_CARATULA.DEL(BE_CARATULA)
            pCargarMaterial()
            Msg("Se elimino el material")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CARATULA = Nothing
            BE_CARATULA = Nothing
        End Try
    End Sub

    Private Sub ucCargarArchivo1_eMensaje(ByVal TX_MENSAJE As String) Handles ucCargarArchivo1.eMensaje
        Err(TX_MENSAJE)
    End Sub

End Class