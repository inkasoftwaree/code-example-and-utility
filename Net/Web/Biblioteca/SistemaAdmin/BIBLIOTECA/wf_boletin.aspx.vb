Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, BE
Partial Class wf_boletin
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then



        End If
    End Sub

    Private Sub ucCriterioMaterial1_eBuscar(ByVal BE_MATERIAL As BE_MATERIAL, ByVal BE_ANALITICO As BE_ANALITICO, ByVal FL_BUSCA As Boolean) Handles ucCriterioMaterial1.eBuscar
        Dim sb As New System.Text.StringBuilder
        sb.Append("<script language=JavaScript>")
        sb.Append("pMostrarBoletin();")
        sb.Append("</script>")
        Dim js As String = sb.ToString()
        If Not ClientScript.IsClientScriptBlockRegistered("pMostrarBoletin") Then
            ClientScript.RegisterClientScriptBlock(Form.GetType, "pMostrarBoletin", js)
        End If
    End Sub

    Private Sub ucCriterioMaterial1_eError(ByVal ex As System.Exception) Handles ucCriterioMaterial1.eError
        ShowErrorMessage(ex)
    End Sub

    Private Sub ucCriterioMaterial1_eErrorMensaje(ByVal TX_MENSAJE As String) Handles ucCriterioMaterial1.eErrorMensaje
        Err(TX_MENSAJE)
    End Sub
End Class