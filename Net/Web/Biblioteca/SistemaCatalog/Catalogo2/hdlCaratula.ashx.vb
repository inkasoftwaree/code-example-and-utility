Option Explicit On
Option Strict On
Imports System.Web
Imports System.Web.Services
Imports JNE.UTILITARIO.Funciones, BE, BL
Public Class hdlCaratula
    Implements System.Web.IHttpHandler

    Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Try 
            BE_CARATULA.ID_MATERIAL = Dame_Entero(context.Request.QueryString("ID_MATERIAL"))
            BE_CARATULA = BL_CARATULA.ID_BL(BE_CARATULA)
            If BE_CARATULA.FL_EXISTE = False Then
                BE_CARATULA.ID_MATERIAL = 0
                BE_CARATULA = BL_CARATULA.ID_BL(BE_CARATULA)
            End If

            If BE_CARATULA.TX_FORMATO.Equals("JPG") Then
                context.Response.ContentType = "image/jpg"
            ElseIf BE_CARATULA.TX_FORMATO.Equals("PDF") Then
                context.Response.ContentType = "image/gif"
                BE_CARATULA.ID_MATERIAL = -1
                BE_CARATULA = BL_CARATULA.ID_BL(BE_CARATULA)
            End If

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