Option Strict On
Option Explicit On 
Imports System.Web.UI.WebControls
Imports UTILITARIO.Funciones, BE, BL
Partial Class wf_tipo_nuevo
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            EstadoPag(Request("estadoPag"))
            hdnID_TIPO.Value = Dame_Texto(Request("ID_TIPO"))
            hdnID_GRUPO.Value = Dame_Texto(Request("ID_GRUPO"))
            pCargarGrupo()
            If Me.Estado = Estado_Actualizacion.Editar Then
                pCargarTipo()
            End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarTipo()
            End If
        End If
    End Sub

    Private Sub pGrabarTipo()
        If Dame_Texto(txtTX_TIPO.Value) Is Nothing Then Err("Ingrese nombre")
        If Err() Then Exit Sub
        Dim BL_TIPO As New BL.BL_TIPO
        Dim BE_TIPO As New BE.BE_TIPO
        Try
            BE_TIPO.ID_TIPO = Dame_Entero(hdnID_TIPO.Value)
            BE_TIPO.ID_GRUPO = Dame_Entero(hdnID_GRUPO.Value)
            BE_TIPO.TX_TIPO = txtTX_TIPO.Value
            BE_TIPO.TX_SIGLA = txtTX_SIGLA.Value
            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_TIPO.Value = Dame_Texto(BL_TIPO.ADD(BE_TIPO))
            ElseIf Me.Estado = Estado_Actualizacion.Editar Then
                BL_TIPO.EDIT(BE_TIPO)
            End If

            pConfirmacion("wf_tipo_nuevo.aspx?ID_TIPO=" & hdnID_TIPO.Value & "&ID_GRUPO=" & hdnID_GRUPO.Value & "&estadoPag=2", "Se grabo el " & tdNombre.InnerText, "BUSCA")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try
    End Sub

    Private Sub pCargarTipo()
        Dim BL_TIPO As New BL.BL_TIPO
        Dim BE_TIPO As New BE.BE_TIPO
        Try
            BE_TIPO.ID_TIPO = Dame_Entero(hdnID_TIPO.Value)
            BE_TIPO = BL_TIPO.ID(BE_TIPO)
            hdnID_TIPO.Value = Dame_Texto(BE_TIPO.ID_TIPO)
            txtTX_TIPO.Value = BE_TIPO.TX_TIPO
            txtTX_SIGLA.Value = BE_TIPO.TX_SIGLA
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
            BE_TIPO.Dispose()
            BE_TIPO = Nothing
        End Try

    End Sub

    Private Sub pCargarGrupo()
        Dim BL_TIPO As New BL_TIPO
        Try
            capTITULO.InnerText = "Mantenimiento " & BL_TIPO.fNombreGrupo(Dame_Entero(hdnID_GRUPO.Value))
            tdNombre.InnerText = BL_TIPO.fNombreGrupo(Dame_Entero(hdnID_GRUPO.Value))
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_TIPO.Dispose()
            BL_TIPO = Nothing
        End Try
    End Sub

End Class

