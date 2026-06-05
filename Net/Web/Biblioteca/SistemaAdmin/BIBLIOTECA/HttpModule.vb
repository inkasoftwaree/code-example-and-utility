Option Explicit On
Option Strict On
Imports System
Imports System.Web
Imports System.Web.Security
Imports System.Web.SessionState
Imports BE.BE_BASE
Public Class HttpModule
    Implements IHttpModule
    Implements IRequiresSessionState
    Private WithEvents _context As HttpApplication
    Private PaginaSolicitada As String
#Region "IHttpModule Members"
    Public Sub Dispose() Implements IHttpModule.Dispose
        ' Ponga aquí el código de limpieza
    End Sub
    Function PaginasExceptuadas() As Boolean
        Dim PaginasBloqueadas As String
        Dim ExtencionesBloqueadas As String
        PaginasBloqueadas = "WF_LOGIN.ASPX|WF_NO_AUTORIZADO.ASPX|WF_LOGOUT.ASPX|RESERVED.REPORTVIEWERWEBCONTROL.AXD|SCRIPTRESOURCE.AXD|WEBRESOURCE.AXD|CONSULTASJSON.ASPX|HDLCARATULA.ASHX"
        ExtencionesBloqueadas = ".CSS|.JS|.JPG|.GIF|.PNG|.DOC|.PDF|.ICO|.TXT|.ASCX"
        If PaginasBloqueadas.Contains(PaginaSolicitada) = True Then
            Return True
        End If
        If ExtencionesBloqueadas.Contains(PaginaSolicitada.Substring(PaginaSolicitada.IndexOf("."))) = True Then
            Return True
        End If
        Return False
    End Function
    Public Sub Init(ByVal context As HttpApplication) Implements IHttpModule.Init
        ' _context = context
        ' PaginasBloqueadas = "WF_LOGIN.ASPX|WF_NO_AUTORIZADO.ASPX|WF_FUNCIONES.ASPX|WF_LOGOUT.ASPX"
        'AddHandler _context.EndRequest, AddressOf Me.OnLeave
        ' _context = context
        'PaginasBloqueadas = "WF_LOGIN.ASPX|WF_NO_AUTORIZADO.ASPX|WF_BUSCALISTACANDIDATO.ASPX|WF_CONSULTAEXPEDIENTEMSE.ASPX|WF_BUSCALISTACANDIDATO_HV.ASPX|WF_LOGOUT.ASPX|RESERVED.REPORTVIEWERWEBCONTROL.AXD|.CSS|.JS|.JPG|.GIF|.PNG|.DOC|.PDF|SCRIPTRESOURCE.AXD|WEBRESOURCE.AXD"
        AddHandler context.AuthenticateRequest, AddressOf Me.OnEnter
        AddHandler context.PreRequestHandlerExecute, AddressOf _context_PreRequestHandlerExecute
        'AddHandler _context.EndRequest, AddressOf Me.OnLeave
    End Sub
#End Region
    Public Sub OnEnter(ByVal s As Object, ByVal e As EventArgs)
        Dim objApp As HttpApplication
        Dim Contexto As HttpContext
        Dim strPath As String
        Dim UserAcept As Integer = 0
        objApp = CType(s, HttpApplication)
        Contexto = objApp.Context
        strPath = Contexto.Request.Path.ToLower()
        PaginaSolicitada = strPath.Substring(strPath.LastIndexOf("/") + 1).Trim().ToUpper

        If PaginasExceptuadas() = False Then
            Try
                If Not (Contexto.User.Identity.Name Is Nothing) Then
                    Try
                        Dim dt As DataTable
                        Dim ID_MODULO As Integer = 84
                        If Contexto.Cache(ID_MODULO & Contexto.User.Identity.Name) Is Nothing Then
                            Dim util As New UTILITARIO.Encriptar_Desencriptar
                            Dim objUsuario As New JNE_Seguridad.Usuario
                            Dim enc As New JNE_Seguridad.Encabezado
                            enc.usuario = UTILITARIO.Encriptar_Desencriptar.Obtener_Cadena("SeguridadUsuario")
                            enc.clave = UTILITARIO.Encriptar_Desencriptar.Obtener_Cadena("SeguridadClave")
                            objUsuario.EncabezadoValue = enc
                            dt = objUsuario.ListarPermisosModulo(Contexto.User.Identity.Name.ToString().Trim(), ID_MODULO).Tables(0)   '- 1 Modulo de seguridad
                            Contexto.Cache.Add(ID_MODULO & Contexto.User.Identity.Name, dt, Nothing, DateTime.Now.AddMinutes(60), TimeSpan.Zero, Caching.CacheItemPriority.Normal, Nothing)
                        Else
                            dt = CType(Contexto.Cache(ID_MODULO & Contexto.User.Identity.Name), DataTable)
                        End If
                        Dim dv As DataView = dt.DefaultView
                        dv.RowFilter = "nomb_pag like'" & PaginaSolicitada.ToUpper & "%'"
                        If dv.Count > 0 Then
                            UserAcept = 1
                        Else
                            UserAcept = 0
                        End If
                    Catch ex As Exception
                        Contexto.Response.Redirect("wf_no_autorizado.aspx?opc=" & ex.Message)
                        Contexto.Response.End()
                    End Try
                    If (UserAcept <> 1) Then
                        Contexto.Response.Redirect("wf_no_autorizado.aspx?opc=" & PaginaSolicitada)
                    End If
                End If
            Catch ex As Exception
                'Contexto.Response.Redirect("SEG_noautorizado.aspx?opc=" & ex.Message)
            End Try
        End If
    End Sub
    Public Sub OnLogRequest(ByVal source As Object, ByVal e As EventArgs) Handles _context.LogRequest
        ' Controla el evento LogRequest para proporcionar una implementación de 
        ' registro personalizado para él
    End Sub
    Private Sub _context_PreRequestHandlerExecute(ByVal sender As Object, ByVal e As System.EventArgs) Handles _context.PreRequestHandlerExecute
        If PaginasExceptuadas() = False Then
            Dim ctx As HttpContext = HttpContext.Current
            If MEE.ID_USUARIO = 0 Then
                ctx.Response.Redirect("wf_logout.aspx")
                'Response.Redirect("wf_logout.aspx")
            End If
        End If
    End Sub
End Class

