Option Explicit On
Option Strict On
Imports System.Net
Imports System.Text
Imports System.Configuration.ConfigurationManager

Public Class Correo_WEB_DAV

    Implements IDisposable

    Private NO_DE_ As String = AppSettings("De")
    Private NO_DE_CLAVE_ As String = AppSettings("DeClave")
    Private NO_SERVIDOR_ As String = AppSettings("ServidorCorreo")
    Private NO_DOMINIO_ As String = AppSettings("Dominio")
    Private NO_PARA_ As String = AppSettings("CorreoPara")
    Private NO_PARA_ERROR_ As String = AppSettings("CorreoPara")
    Private TX_ASUNTO_ As String
    Private TX_CONTENIDO_ As String
    Private FL_RESULTADO_ As Boolean

    Public Property NO_PARA_ERROR() As String
        Get
            Return NO_PARA_ERROR_
        End Get
        Set(ByVal value As String)
            NO_PARA_ERROR_ = value
        End Set
    End Property

    Public Property NO_DOMINIO() As String
        Get
            Return NO_DOMINIO_
        End Get
        Set(ByVal value As String)
            NO_DOMINIO_ = value
        End Set
    End Property

    Public Property FL_RESULTADO() As Boolean
        Get
            Return FL_RESULTADO_
        End Get
        Set(ByVal value As Boolean)
            FL_RESULTADO_ = value
        End Set
    End Property

    Public Property TX_CONTENIDO() As String
        Get
            Return TX_CONTENIDO_
        End Get
        Set(ByVal value As String)
            TX_CONTENIDO_ = value
        End Set
    End Property

    Public Property TX_ASUNTO() As String
        Get
            Return TX_ASUNTO_
        End Get
        Set(ByVal value As String)
            TX_ASUNTO_ = value
        End Set
    End Property

    Public Property NO_PARA() As String
        Get
            Return NO_PARA_
        End Get
        Set(ByVal value As String)
            NO_PARA_ = value
        End Set
    End Property

    Public Property NO_SERVIDOR() As String
        Get
            Return NO_SERVIDOR_
        End Get
        Set(ByVal value As String)
            NO_SERVIDOR_ = value
        End Set
    End Property

    Public Property NO_DE_CLAVE() As String
        Get
            Return NO_DE_CLAVE_
        End Get
        Set(ByVal value As String)
            NO_DE_CLAVE_ = value
        End Set
    End Property



    Public Property NO_DE() As String
        Get
            Return NO_DE_
        End Get
        Set(ByVal value As String)
            NO_DE_ = value
        End Set
    End Property

    Public Function Enviar(Optional ByVal fl_error As Boolean = False) As Boolean
        If fl_error = True Then
            NO_PARA_ = NO_PARA_ERROR_
        End If
        Dim PUTRequest As System.Net.HttpWebRequest
        Dim PUTResponse As System.Net.HttpWebResponse
        Dim MOVERequest As System.Net.HttpWebRequest
        Dim MOVEResponse As System.Net.HttpWebResponse
        Dim MyCredentialCache As System.Net.CredentialCache
        Dim PUTRequestStream As System.IO.Stream = Nothing
        Dim bytes() As Byte
        Try
            Dim TX_MailboxURI_ As String = ""
            Dim TX_SubURI_ As String = ""
            Dim TX_TempURI_ As String = ""
            Dim TX_BODY_ As String = ""
            TX_MailboxURI_ = "http://" & Me.NO_SERVIDOR_ + "/exchange/" & Me.NO_DE_
            TX_SubURI_ = "http://" & NO_SERVIDOR_ + "/exchange/" & NO_DE_ & "/##DavMailSubmissionURI##/"
            TX_TempURI_ = "http://" & NO_SERVIDOR_ + "/exchange/" & NO_DE_ & "/" & Me.TX_ASUNTO_ & ".eml/"
            TX_BODY_ = "To: " & NO_PARA_ & Environment.NewLine & _
            "Subject: " + Me.TX_ASUNTO_ + Environment.NewLine & _
            "Date: " & System.DateTime.Now.ToString & _
            "X-Mailer: test mailer" + Environment.NewLine & _
            "MIME-Version: 1.0" + Environment.NewLine & _
            "Content-Type: text/html;" & Environment.NewLine & _
            "Charset = ""iso-8859-1""" & Environment.NewLine & _
            "Content-Transfer-Encoding: 7bit" & Environment.NewLine & _
            Environment.NewLine & Me.TX_CONTENIDO_
            MyCredentialCache = New System.Net.CredentialCache()
            MyCredentialCache.Add(New System.Uri(TX_MailboxURI_), "Basic", New System.Net.NetworkCredential(Me.NO_DE_, Me.NO_DE_CLAVE_, Me.NO_DOMINIO_))
            PUTRequest = CType(HttpWebRequest.Create(TX_TempURI_), System.Net.HttpWebRequest)
            PUTRequest.Credentials = MyCredentialCache
            PUTRequest.Method = "PUT"
            bytes = Encoding.UTF8.GetBytes(CType(TX_BODY_, String))
            PUTRequest.ContentLength = bytes.Length
            PUTRequestStream = PUTRequest.GetRequestStream()
            PUTRequestStream.Write(bytes, 0, bytes.Length)
            PUTRequestStream.Close()
            PUTRequest.ContentType = "message/rfc822"
            PUTResponse = CType(PUTRequest.GetResponse(), System.Net.HttpWebResponse)
            MOVERequest = CType(HttpWebRequest.Create(TX_TempURI_), System.Net.HttpWebRequest)
            MOVERequest.Credentials = MyCredentialCache
            MOVERequest.Method = "MOVE"
            MOVERequest.Headers.Add("Destination", TX_SubURI_)
            MOVEResponse = CType(MOVERequest.GetResponse(), System.Net.HttpWebResponse)
            'Console.WriteLine("Message successfully sent.")
            PUTResponse.Close()
            MOVEResponse.Close()
        Catch ex As Exception
            Dim o As String = ""
        Finally
            PUTRequest = Nothing
            PUTResponse = Nothing
            MOVERequest = Nothing
            MOVEResponse = Nothing
            MyCredentialCache = Nothing
            PUTRequestStream.Dispose()
            bytes = Nothing
        End Try
    End Function


    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes

    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If
            NO_DE_ = Nothing
            NO_DE_CLAVE_ = Nothing

            NO_SERVIDOR_ = Nothing
            NO_DOMINIO_ = Nothing
            NO_PARA_ = Nothing
            TX_ASUNTO_ = Nothing
            TX_CONTENIDO_ = Nothing
            FL_RESULTADO_ = Nothing
            ' TODO: Liberar su propio estado (objetos no administrados).
            ' TODO: Establecer campos grandes como Null.
        End If
        Me.disposedValue = True
    End Sub

#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

End Class
