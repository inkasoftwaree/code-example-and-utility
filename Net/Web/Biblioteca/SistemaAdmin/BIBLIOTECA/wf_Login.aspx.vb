Option Strict On
Option Explicit On
Imports System.Web.Security
Imports System.Configuration.ConfigurationSettings
Imports System.Xml
Imports System.Reflection.Assembly
Imports System.Web.UI
Imports UTILITARIO.Encriptar_Desencriptar, BE, UTILITARIO.Funciones, BE.BE_BASE
Partial Class wf_Login
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdn_bandera.Value.Trim.ToUpper = "ACEPTA" Then
                hdn_bandera.Value = ""
                p_Ingresar()
            End If
        End If
    End Sub

    Private Sub p_Ingresar()
        If txt_usuario.Value = "" And txt_clave.Value = "" Then Response.Write("<script>alert('Ingrese Usuario o Clave');</script>") : Exit Sub
        Dim JNE_Seguridad As New JNE_Seguridad.Usuario
        Dim enc As New JNE_Seguridad.Encabezado
        Dim BE_SESSION As New BE_SESSION
        Try
            enc.usuario = Obtener_Cadena("SeguridadUsuario").ToString
            enc.clave = Obtener_Cadena("SeguridadClave").ToString
            JNE_Seguridad.EncabezadoValue = enc

            Dim tx_res As String = JNE_Seguridad.ValidaUsuario(BE_SESSION.ID_MODULO, Seguridad_Encriptar(txt_usuario.Value), Seguridad_Encriptar(txt_clave.Value.ToString), Request.UserHostAddress)
            Dim resp() As String = tx_res.Split(Char.Parse("-"))
            If Not (resp(0) = "1" Or resp(0) = "2") Then
                Response.Write("<script>alert('" & resp(1) & "');</script>")
                'If resp(0) = "4" Or resp(0) = "6" Then  '- Necesita cambio de clave
            Else
                '- Cargar opciones del usuario
                Dim dt As DataTable = JNE_Seguridad.ListarUsuario(txt_usuario.Value).Tables(0)
                BE_SESSION.TX_USUARIO = txt_usuario.Value
                BE_SESSION.ID_USUARIO = Dame_Entero(dt.Rows(0)("idUsuario"))
                BE_SESSION.TX_TIPO_USUARIO = Dame_Texto(dt.Rows(0)("TipoUsuario"))
                BE_SESSION.ID_AREA = Dame_Entero(dt.Rows(0)("CodigoSubArea"))
                BE_SESSION.TX_AREA = Dame_Texto(dt.Rows(0)("DescripcionSubArea"))
                BE_SESSION.TX_NOMBRE_TRABAJADOR = Dame_Texto(dt.Rows(0)("Nombre")) & " " & Dame_Texto(dt.Rows(0)("ApellidoPaterno")) & " " & Dame_Texto(dt.Rows(0)("ApellidoMaterno"))
                SESION_CEDIE = fSerializar(Of BE_SESSION)(BE_SESSION)
                '- Guardar ticket de login
                Dim objTicket As FormsAuthenticationTicket
                Dim objCookie As HttpCookie
                objTicket = New FormsAuthenticationTicket(1, txt_usuario.Value, Date.Now, Date.Today.AddMinutes(60), False, "")
                objCookie = New HttpCookie(".aspprotect~net")
                objCookie.Value = FormsAuthentication.Encrypt(objTicket)
                Response.Cookies.Add(objCookie)
                Cache.Remove(txt_usuario.Value)
                FormsAuthentication.RedirectFromLoginPage(txt_usuario.Value, False)
            End If
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            JNE_Seguridad.Dispose()
            JNE_Seguridad = Nothing
        End Try
    End Sub

End Class