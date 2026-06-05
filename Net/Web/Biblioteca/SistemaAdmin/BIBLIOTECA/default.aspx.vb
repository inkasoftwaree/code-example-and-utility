Option Strict On
Option Explicit On
Imports BE.BE_BASE, BE, BL, UTILITARIO.Funciones
Partial Class default_
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then

            '' p_Bienvenida.InnerHtml = "Bienvenido(a) <br><br>" & MEE.TX_NOMBRE_TRABAJADOR & "<br>"
        Else
            If hdnBANDERA.Value = "COPIASEGURIDAD" Then
                hdnBANDERA.Value = ""
                pCopiaSeguridad()
            End If
        End If
    End Sub
    Private Sub pCopiaSeguridad()
        Dim BL_PARAMETRO As New BL_PARAMETRO
        Try
            BL_PARAMETRO.BD_COPIA_SEGURIDAD(fRutaCOpiaSegurdad)
            Msg("Se realizo la copia de Seguridad con Exito")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_PARAMETRO.Dispose()
            BL_PARAMETRO = Nothing
        End Try
    End Sub
End Class
