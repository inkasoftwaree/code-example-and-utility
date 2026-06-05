Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, BE, BL
Partial Class frm_Analitico_Publicacion
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not Page.IsPostBack Then
            EstadoPag(Request("estadoPag"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            hdnID_ADQUISICION.Value = Dame_Texto(Request("ID_ADQUISICION"))
            hdnID_ANALITICO.Value = Dame_Texto(Request("ID_ANALITICO"))
            ucEtiquetaMaterial1.fCargarMaterial(Dame_Entero(hdnID_MATERIAL.Value))
            pCargarAdquisicion()
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarAnaliticoPublicacion()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaAnalitico()
            End If
        End If
    End Sub

    Private Sub pCargarAdquisicion()
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim BE_ADQUISICION As New BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)
            BE_ADQUISICION = BL_ADQUISICION.ID(BE_ADQUISICION)
            hdnID_ADQUISICION.Value = BE_ADQUISICION.ID_ADQUISICION.ToString
            lblADQUISICION.InnerHtml = "<font color=#808080>N°  </font>" & BE_ADQUISICION.NU_ADQUISICION.ToString.PadLeft(4, Convert.ToChar("0")) & "-" & BE_ADQUISICION.TX_ANO & ", <font color=#808080>Periodo:</font>" & BE_ADQUISICION.TX_PERIODO
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub

    Private Sub pCargarAnaliticoPublicacion()
        Dim BL_ANALITICO As New BL_ANALITICO
        Dim BE_ANALITICO As New BE_ANALITICO
        Dim BL_ANALITICO_AUTOR As New BL.BL_ANALITICO_AUTOR
        Dim BE_ANALITICO_AUTOR As New BE.BE_ANALITICO_AUTOR
        Dim BL_ANALITICO_DESCRIPTOR As New BL.BL_ANALITICO_DESCRIPTOR
        Dim BE_ANALITICO_DESCRIPTOR As New BE.BE_ANALITICO_DESCRIPTOR
        Try

            BE_ANALITICO.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            BE_ANALITICO = BL_ANALITICO.ID(BE_ANALITICO)
            txtTX_TITULO.Value = BE_ANALITICO.TX_TITULO_ANALITICO
            txtNumeroPagina1.Value = BE_ANALITICO.NU_PAGINA_INI.ToString
            txtNumeroPagina2.Value = BE_ANALITICO.NU_PAGINA_FIN.ToString
            txtTX_RESUMEN.Value = BE_ANALITICO.TX_RESUMEN
            hdnID_MATERIAL.Value = BE_ANALITICO.ID_MATERIAL.ToString
            hdnID_ADQUISICION.Value = BE_ANALITICO.ID_ADQUISICION.ToString

            'AUTORES
            BE_ANALITICO_AUTOR.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ulAUTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_ANALITICO_AUTOR)(BL_ANALITICO_AUTOR.lst(BE_ANALITICO_AUTOR), "ID_AUTOR", "TX_AUTOR_ANALITICO")

            'DESCRIPTORES
            BE_ANALITICO_DESCRIPTOR.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ulDESCRIPTOR.InnerHtml = fHtmlItemAutocomplete(Of BE.BE_ANALITICO_DESCRIPTOR)(BL_ANALITICO_DESCRIPTOR.lst(BE_ANALITICO_DESCRIPTOR), "ID_DESCRIPTOR", "TX_DESCRIPTOR")


        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
            BE_ANALITICO_AUTOR.Dispose()
            BE_ANALITICO_AUTOR = Nothing
            BL_ANALITICO_AUTOR.Dispose()
            BL_ANALITICO_AUTOR = Nothing
            BE_ANALITICO_DESCRIPTOR.Dispose()
            BE_ANALITICO_DESCRIPTOR = Nothing
        End Try
    End Sub

    Private Sub pGrabaAnalitico()
        Dim ANALITICO As New BE_ANALITICO
        Dim BL_ANALITICO As New BL_ANALITICO
        Try
            ANALITICO.ID_ANALITICO = Dame_Entero(hdnID_ANALITICO.Value)
            ANALITICO.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            ANALITICO.ID_ADQUISICION = Dame_Entero(hdnID_ADQUISICION.Value)
            ANALITICO.TX_TITULO_ANALITICO = Dame_Texto(txtTX_TITULO.Value)

            If txtNumeroPagina1.Value.Trim <> "" Then
                ANALITICO.NU_PAGINA_INI = Dame_Entero(txtNumeroPagina1.Value)
            End If

            If txtNumeroPagina2.Value.Trim <> "" Then
                ANALITICO.NU_PAGINA_FIN = Dame_Entero(txtNumeroPagina2.Value)
            End If

            ANALITICO.TX_RESUMEN = Dame_Texto(txtTX_RESUMEN.Value)
            ANALITICO.ID_TIPO_MATERIAL = 5

            If hdnDESCRIPTOR.Value.Trim.Equals("") = False Then
                For Each DESCRIPTOR As Item In fItemsAutocomplete(hdnDESCRIPTOR)
                    Dim _ITEM As New BE.BE_ANALITICO_DESCRIPTOR
                    _ITEM.ID_DESCRIPTOR = DESCRIPTOR.CODIGO
                    ANALITICO.ANALITICO_DESCRIPTOR.Add(_ITEM)
                Next
            End If

            If hdnAUTOR.Value.Trim.Equals("") = False Then
                For Each AUTOR As Item In fItemsAutocomplete(hdnAUTOR)
                    Dim _ITEM As New BE.BE_ANALITICO_AUTOR
                    _ITEM.ID_AUTOR = AUTOR.CODIGO
                    ANALITICO.ANALITICO_AUTOR.Add(_ITEM)
                Next
            End If

            If Estado = Estado_Actualizacion.Grabar Then
                hdnID_ANALITICO.Value = Dame_Texto(BL_ANALITICO.ADD(ANALITICO))
            ElseIf Estado = Estado_Actualizacion.Editar Then
                BL_ANALITICO.EDIT(ANALITICO)
            End If

            pConfirmacion("frm_Analitico_Publicacion.aspx?ID_ADQUISICION=" & hdnID_ADQUISICION.Value & "&ID_ANALITICO=" & hdnID_ANALITICO.Value & "&ID_MATERIAL=" & hdnID_MATERIAL.Value & "&estadoPag=2", "Se grabo el Análisis de la Publicación", "BUSCA")
            'pCargarAnaliticoPublicacion()
            Msg("Se grabo el Análisis de la Publicación")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
            ANALITICO.Dispose()
            ANALITICO = Nothing
        End Try
    End Sub

End Class
