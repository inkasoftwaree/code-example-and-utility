Option Strict On
Option Explicit On 
Imports System.Collections.Generic
Imports System.Text
Imports UTILITARIO.Funciones, BL, BE
Partial Class wf_fuente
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
    '''   	[Jonatan Abregu Chalco]	16/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_FUENTE.Value = Dame_Texto(Request("ID_FUENTE"))
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarFuente()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabaFuente()
            End If
        End If
    End Sub

    Private Sub pCargarFuente()
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.ID_FUENTE = Dame_Entero(hdnID_FUENTE.Value)
            BE_FUENTE = BL_FUENTE.ID(BE_FUENTE)
            txtTX_FUENTE.Value = BE_FUENTE.TX_FUENTE
            txtTX_URL.Value = BE_FUENTE.TX_URL
            cboFUENTE.Value = Dame_Texto(BE_FUENTE.ID_TIPO_FUENTE)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub


    Private Sub pGrabaFuente()
        If Dame_Texto(txtTX_FUENTE.Value) Is Nothing Then Msg("Ingrese nombre de la Fuente") : Exit Sub
        Dim BL_FUENTE As New BL_FUENTE
        Dim BE_FUENTE As New BE_FUENTE
        Try
            BE_FUENTE.ID_FUENTE = Dame_Entero(hdnID_FUENTE.Value)
            BE_FUENTE.TX_FUENTE = txtTX_FUENTE.Value
            BE_FUENTE.TX_URL = txtTX_URL.Value
            BE_FUENTE.ID_TIPO_FUENTE = Dame_Entero(cboFUENTE.Value)
            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_FUENTE.Value = Dame_Texto(BL_FUENTE.ADD(BE_FUENTE))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_FUENTE.EDIT(BE_FUENTE)
            End If
            pConfirmacion("wf_fuente.aspx?estadoPag=2&ID_FUENTE=" & hdnID_FUENTE.Value, "Se Grabo la Fuente", "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_FUENTE.Dispose()
            BL_FUENTE = Nothing
            BE_FUENTE.Dispose()
            BE_FUENTE = Nothing
        End Try
    End Sub
End Class
