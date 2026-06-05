Partial Class wf_no_autorizado
    Inherits System.Web.UI.Page


    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        lblOpcion.Text = Request("opc")
    End Sub

End Class
