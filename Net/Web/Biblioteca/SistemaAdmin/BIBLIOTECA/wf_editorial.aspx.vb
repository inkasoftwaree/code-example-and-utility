Option Strict On
Option Explicit On 
Imports System.Collections.Generic
Imports System.Text
Imports UTILITARIO.Funciones
Partial Class wf_editorial
    Inherits PageBase

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento del Formulario el cual ejecuta funciones al realizar un refresco de la Pagina
    ''' </summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_EDITORIAL.Value = Dame_Texto(Request("ID_EDITORIAL"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarEditorial()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaEditorial()
            End If
        End If
    End Sub

    Private Sub pCargarEditorial()
        Dim BL_EDITORIAL As New BL.BL_EDITORIAL
        Dim BE_EDITORIAL As New BE.BE_EDITORIAL
        Try
            BE_EDITORIAL.ID_EDITORIAL = Dame_Entero(hdnID_EDITORIAL.Value)
            BE_EDITORIAL = BL_EDITORIAL.id(BE_EDITORIAL)
            txtTX_EDITORIAL.Value = BE_EDITORIAL.TX_EDITORIAL
            txtTX_DIRECCION.Value = BE_EDITORIAL.TX_DIRECCION
            txtTX_URL.Value = BE_EDITORIAL.TX_URL

            If BE_EDITORIAL.ID_PAIS > 0 Then
                ulPAIS.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, BE_EDITORIAL.ID_PAIS.ToString, BE_EDITORIAL.TX_PAIS)
            End If


            txtTX_CIUDAD.Value = BE_EDITORIAL.TX_CIUDAD
            txtTX_COMENTARIO.Value = BE_EDITORIAL.TX_COMENTARIO
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
        End Try
    End Sub


    Private Sub pGrabaEditorial()
        'Campos de validacion de ingresos
        If txtTX_EDITORIAL.Value.Length = 0 Then Exit Sub

        'Fin Campos de validacion de ingresos
        Dim BL_EDITORIAL As New BL.BL_EDITORIAL
        Dim BE_EDITORIAL As New BE.BE_EDITORIAL
        Try
            BE_EDITORIAL.ID_EDITORIAL = Dame_Entero(hdnID_EDITORIAL.Value)
            BE_EDITORIAL.TX_EDITORIAL = txtTX_EDITORIAL.Value
            BE_EDITORIAL.TX_DIRECCION = txtTX_DIRECCION.Value
            BE_EDITORIAL.TX_URL = txtTX_URL.Value
            BE_EDITORIAL.TX_CIUDAD = txtTX_CIUDAD.Value
            BE_EDITORIAL.TX_COMENTARIO = txtTX_COMENTARIO.Value

            For Each PAIS As Item In fItemsAutocomplete(hdnPAIS)
                BE_EDITORIAL.ID_PAIS = PAIS.CODIGO
            Next

            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_EDITORIAL.Value = Dame_Texto(BL_EDITORIAL.ADD(BE_EDITORIAL))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_EDITORIAL.EDIT(BE_EDITORIAL)
            End If
            pConfirmacion("wf_editorial.aspx?estadoPag=2&ID_EDITORIAL=" & hdnID_EDITORIAL.Value, "Se Grabo la Editorial", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_EDITORIAL.Dispose()
            BL_EDITORIAL = Nothing
            BE_EDITORIAL.Dispose()
            BE_EDITORIAL = Nothing
        End Try
    End Sub
End Class
