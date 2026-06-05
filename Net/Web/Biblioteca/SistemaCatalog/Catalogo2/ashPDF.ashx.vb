Imports System.Web
Imports System.Web.Services
Imports JNE.UTILITARIO.Funciones, BE, BL
Public Class ashPDF
    Implements System.Web.IHttpHandler

    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Try
            BE_CARATULA.ID_MATERIAL = Dame_Entero(context.Request.QueryString("ID_MATERIAL"))
            BE_CARATULA = BL_CARATULA.ID_BL(BE_CARATULA)
            context.Response.ContentType = "Application/pdf"
            Dim strm As New System.IO.MemoryStream(CType(BE_CARATULA.BL_IMAGEN, Byte()), True)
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

    ReadOnly Property IsReusable() As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

End Class