Option Strict On
Option Explicit On
Imports UTILITARIO.Funciones, BL, BE
Partial Class frm_Analitico
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not Page.IsPostBack Then
            EstadoPag(Request("estadoPag"))
            hdnID_ANALITICO.Value = Request("ID_ANALITICO").ToString
            hdnID_MATERIAL.Value = Request("ID_MATERIAL").ToString
            ucEtiquetaMaterial1.fCargarMaterial(Dame_Entero(hdnID_MATERIAL.Value))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarAnalitico()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaAnalitico()
            End If
        End If
    End Sub
 
    Private Sub pCargarAnalitico()
        Dim BL_ANALITICO As New BL_ANALITICO
        Dim ANALITICO As New BE_ANALITICO
        Dim BL_ANALITICO_AUTOR As New BL_ANALITICO_AUTOR
        Dim ANALITICO_AUTOR As New BE_ANALITICO_AUTOR
        Dim BL_ANALITICO_DESCRIPTOR As New BL_ANALITICO_DESCRIPTOR
        Dim ANALITICO_DESCRIPTOR As New BE_ANALITICO_DESCRIPTOR
        Try
            ANALITICO.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ANALITICO = BL_ANALITICO.ID(ANALITICO)
            txtTX_TITULO.Value = ANALITICO.TX_TITULO_ANALITICO
            txtNumeroPagina1.Value = ANALITICO.NU_PAGINA_INI.ToString
            txtNumeroPagina2.Value = ANALITICO.NU_PAGINA_FIN.ToString
            txtTX_RESUMEN.Value = ANALITICO.TX_RESUMEN

            'AUTORES
            ANALITICO_AUTOR.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_ANALITICO_AUTOR)(BL_ANALITICO_AUTOR.lst(ANALITICO_AUTOR), "ID_AUTOR", "TX_AUTOR_ANALITICO")

            'DESCRIPTORES
            ANALITICO_DESCRIPTOR.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ulDESCRIPTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_ANALITICO_DESCRIPTOR)(BL_ANALITICO_DESCRIPTOR.lst(ANALITICO_DESCRIPTOR), "ID_DESCRIPTOR", "TX_DESCRIPTOR")


        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            ANALITICO.Dispose()
            ANALITICO = Nothing
            ANALITICO_AUTOR.Dispose()
            ANALITICO_AUTOR = Nothing
            BL_ANALITICO_AUTOR.Dispose()
            BL_ANALITICO_AUTOR = Nothing
            BL_ANALITICO_DESCRIPTOR.Dispose()
            BL_ANALITICO_DESCRIPTOR = Nothing
            ANALITICO_DESCRIPTOR.Dispose()
            ANALITICO_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabaAnalitico()
        Dim ANALITICO As New BE_ANALITICO
        Dim BL_ANALITICO As New BL_ANALITICO
        Dim BE_ANALITICO_AUTOR As New BE_ANALITICO_AUTOR
        Dim BE_ANALITICO_DESCRIPTOR As New BE_ANALITICO_DESCRIPTOR
        Try
            ANALITICO.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ANALITICO.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)

            If ANALITICO.ID_MATERIAL = 0 Then pError.InnerText = "Falta escojer el Material Monografico" : Exit Sub

            ANALITICO.TX_TITULO_ANALITICO = Dame_Texto(txtTX_TITULO.Value)
            ANALITICO.NU_PAGINA_INI = Dame_Entero(txtNumeroPagina1.Value)
            ANALITICO.NU_PAGINA_FIN = Dame_Entero(txtNumeroPagina2.Value)
            ANALITICO.TX_RESUMEN = Traslado_Invertido(txtTX_RESUMEN.Value)
            ANALITICO.ID_TIPO_MATERIAL = 4

            If hdnDESCRIPTOR.Value.Trim.Equals("") = False Then
                For Each DESCRIPTOR As Item In fItemsAutocomplete(hdnDESCRIPTOR)
                    Dim _ITEM As New BE.BE_ANALITICO_DESCRIPTOR
                    _ITEM.ID_DESCRIPTOR = DESCRIPTOR.CODIGO
                    ANALITICO.ANALITICO_DESCRIPTOR.Add(_ITEM)
                Next
            End If

            If hdnAUTOR.Value.Trim.Equals("") = False Then
                For Each AUTOR As Item In fItemsAutocomplete(hdnAUTOR)
                    Dim _ITEM As New BE_ANALITICO_AUTOR
                    _ITEM.ID_AUTOR = AUTOR.CODIGO
                    ANALITICO.ANALITICO_AUTOR.Add(_ITEM)
                Next
            End If

            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_ANALITICO.Value = Dame_Texto(BL_ANALITICO.ADD(ANALITICO))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_ANALITICO.EDIT(ANALITICO)
            End If

            pConfirmacion("frm_Analitico.aspx?ID_ANALITICO=" & hdnID_ANALITICO.Value & "&ID_MATERIAL=" & hdnID_MATERIAL.Value & "&estadoPag=2", "Se grabo el Análisis Monográfico", "BUSCA")

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            ANALITICO.Dispose()
            ANALITICO = Nothing
            BE_ANALITICO_AUTOR.Dispose()
            BE_ANALITICO_AUTOR = Nothing
            BE_ANALITICO_DESCRIPTOR.Dispose()
            BE_ANALITICO_DESCRIPTOR = Nothing
        End Try
    End Sub

End Class
