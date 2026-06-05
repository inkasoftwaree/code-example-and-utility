Option Explicit On
Option Strict On
Imports System.Web
Imports System.Web.Services
Imports JNE.UTILITARIO.Funciones
Public Class hdlCaratula
    Implements System.Web.IHttpHandler

    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        Dim BL_CARATULA As New BL.BL_CARATULA
        Try
            context.Response.ContentType = "image/jpg"
            Dim strm As System.IO.Stream = BL_CARATULA.ID(Dame_Entero(context.Request.QueryString("ID_MATERIAL")))
            Dim buffer() As Byte = New Byte(4095) {}
            Dim byteSeq As Integer = strm.Read(buffer, 0, 4096)
            While byteSeq > 0
                context.Response.OutputStream.Write(buffer, 0, byteSeq)
                byteSeq = strm.Read(buffer, 0, 4096)
            End While
        Catch ex As Exception
            context.Response.Write("<div class='pregunta'>Sin Caratula</div>")
        Finally
            BL_CARATULA.Dispose()
            BL_CARATULA = Nothing
        End Try
    End Sub
    'Function fCaratula(ByVal ID_MATERIAL As Integer) As System.IO.Stream
    '    Dim BL_CARATULA As New BL.BL_CARATULA
    '    Try
    '        Return BL_CARATULA.ID(ID_MATERIAL)
    '    Catch ex As Exception
    '        Dim o As String = ""
    '    Finally
    '        BL_CARATULA.Dispose()
    '        BL_CARATULA = Nothing
    '    End Try
    'End Function
    ReadOnly Property IsReusable() As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

End Class