Option Strict On
Option Explicit On 
Imports System.Collections.Generic
Imports System.Text
Imports UTILITARIO.Funciones
Partial Class wf_distribuidor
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
            hdnID_DISTRIBUIDOR.Value = Dame_Texto(Request("ID_DISTRIBUIDOR"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarDistribuidor()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarDistribuidor()
            End If
        End If

    End Sub

    Private Sub pCargarDistribuidor()
        Dim BL_DISTRIBUIDOR As New BL.BL_DISTRIBUIDOR
        Dim BE_DISTRIBUIDOR As New BE.BE_DISTRIBUIDOR
        Try
            BE_DISTRIBUIDOR.ID_DISTRIBUIDOR = CType(hdnID_DISTRIBUIDOR.Value, Integer)
            BE_DISTRIBUIDOR = CType(BL_DISTRIBUIDOR.id(BE_DISTRIBUIDOR), BE.BE_DISTRIBUIDOR)

            txtTX_DISTRIBUIDOR.Value = BE_DISTRIBUIDOR.TX_DISTRIBUIDOR
            txtTX_DIRECCION.Value = BE_DISTRIBUIDOR.TX_DIRECCION
            txtTX_URL.Value = BE_DISTRIBUIDOR.TX_URL

            If BE_DISTRIBUIDOR.ID_PAIS > 0 Then
                ulPAIS.InnerHtml = fHtmlItemAutocomplete(Of Object)(Nothing, BE_DISTRIBUIDOR.ID_PAIS.ToString, BE_DISTRIBUIDOR.TX_PAIS)
            End If
            txtTX_CIUDAD.Value = BE_DISTRIBUIDOR.TX_CIUDAD
            txtTX_COMENTARIO.Value = BE_DISTRIBUIDOR.TX_COMENTARIO

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DISTRIBUIDOR.Dispose()
            BL_DISTRIBUIDOR = Nothing
            BE_DISTRIBUIDOR.Dispose()
            BE_DISTRIBUIDOR = Nothing
        End Try

    End Sub


    Private Sub pGrabarDistribuidor()
        If txtTX_DISTRIBUIDOR.Value.Length = 0 Then Exit Sub
        Dim BL_DISTRIBUIDOR As New BL.BL_DISTRIBUIDOR
        Dim BE_DISTRIBUIDOR As New BE.BE_DISTRIBUIDOR
        Try
            BE_DISTRIBUIDOR.ID_DISTRIBUIDOR = CType(hdnID_DISTRIBUIDOR.Value, Integer)
            BE_DISTRIBUIDOR.TX_DISTRIBUIDOR = txtTX_DISTRIBUIDOR.Value
            BE_DISTRIBUIDOR.TX_DIRECCION = txtTX_DIRECCION.Value
            BE_DISTRIBUIDOR.TX_URL = txtTX_URL.Value

            If hdnPAIS.Value.Trim.Equals("") = False Then
                For Each PAIS As Item In fItemsAutocomplete(hdnPAIS)
                    BE_DISTRIBUIDOR.ID_PAIS = PAIS.CODIGO
                Next
            End If

            BE_DISTRIBUIDOR.TX_CIUDAD = txtTX_CIUDAD.Value
            BE_DISTRIBUIDOR.TX_COMENTARIO = txtTX_COMENTARIO.Value

            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_DISTRIBUIDOR.Value = Dame_Texto(BL_DISTRIBUIDOR.ADD(BE_DISTRIBUIDOR))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_DISTRIBUIDOR.EDIT(BE_DISTRIBUIDOR)
            End If
            pConfirmacion("wf_distribuidor.aspx?estadoPag=2&ID_DISTRIBUIDOR=" & hdnID_DISTRIBUIDOR.Value, "Se grabo el Distribuidor", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_DISTRIBUIDOR.Dispose()
            BL_DISTRIBUIDOR = Nothing
            BE_DISTRIBUIDOR.Dispose()
            BE_DISTRIBUIDOR = Nothing
        End Try
    End Sub
End Class
