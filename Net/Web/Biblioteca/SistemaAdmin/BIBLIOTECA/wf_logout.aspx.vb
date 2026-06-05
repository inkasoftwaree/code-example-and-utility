Option Explicit On 
Option Strict On
Imports System.Diagnostics
Imports System.Web.Security
Imports BE.BE_BASE
Partial Class wf_logout
    Inherits System.Web.UI.Page
    Private Declare Auto Function SetProcessWorkingSetSize Lib "kernel32.dll" (ByVal procHandle As IntPtr, ByVal min As Int32, ByVal max As Int32) As Boolean
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Cache.Remove("menu")
        Catch ex As Exception
        Finally
            Session.Clear()
            Session.Abandon()
            FormsAuthentication.SignOut()
            ClearMemory()
            ''Response.Redirect("default.aspx", True)
            ''Response.Redirect("wf_Login.aspx", True)
        End Try
    End Sub
    Public Sub ClearMemory()
        Try
            Dim Mem As Process
            Mem = Process.GetCurrentProcess()
            SetProcessWorkingSetSize(Mem.Handle, -1, -1)
        Catch ex As Exception
            'Control de errores
        End Try
    End Sub
End Class
