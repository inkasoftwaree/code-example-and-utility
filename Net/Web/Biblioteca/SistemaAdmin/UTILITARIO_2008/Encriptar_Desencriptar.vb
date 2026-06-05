Option Strict On
Option Explicit On 
Imports System.Security.Cryptography
Imports System.Configuration.ConfigurationManager
Imports System.Web
Public Class Encriptar_Desencriptar
    Private Declare Ansi Function GetPrivateProfileString Lib "kernel32.dll" Alias _
        "GetPrivateProfileStringA" (ByVal lpApplicationName As String, _
                                    ByVal lpKeyName As String, _
                                    ByVal lpDefault As String, _
                                    ByVal lpReturnedString As String, _
                                    ByVal nSize As Integer, _
                                    ByVal lpFileName As String) As Integer


    Shared Function Desencriptar_CN(ByVal TX_ESQUEMA As String, ByVal KEY As String) As String
        'Return "user id= compartido;data source=opelec;password=castell323" 'tx_conexion
        Dim tx_conexion As String = ""
        Try
            If HttpRuntime.Cache.Item(TX_ESQUEMA) Is Nothing Then
                ''tx_conexion = DecryptTripleDES(ConnectionStrings(TX_ESQUEMA).ToString, KEY)
                tx_conexion = Funciones.Dame_Texto(ConnectionStrings(TX_ESQUEMA))
                HttpRuntime.Cache.Insert(TX_ESQUEMA, tx_conexion, Nothing, DateTime.Now.AddHours(12), TimeSpan.Zero, System.Web.Caching.CacheItemPriority.High, Nothing)
            Else
                tx_conexion = HttpRuntime.Cache(TX_ESQUEMA).ToString()
            End If
            Return tx_conexion
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Shared Function Seguridad_Encriptar(ByVal valor As String) As String
        Dim key As String = Leer_Valor("SEGURIDAD", "SeguridadKey")
        Return EncryptTripleDES(valor, key.Substring(3))
    End Function
    Public Shared Function Obtener_Cadena(ByVal valor As String) As String
        Return Leer_Valor("SEGURIDAD", valor)
    End Function
    'Funcion Que lee el valor de la Cadena de Conexion
    Public Shared Function Leer_Valor(ByVal seccion As String, ByVal key As String) As String
        Dim tx_Ruta_Archivo_Ini As String = Obtener_Ruta()
        Return Leer_Archivo(tx_Ruta_Archivo_Ini, seccion, key)
    End Function

    'Obtiene la ruta del archivo .INI que contiene Usuarios y Claves de Seguridad
    Private Shared Function Obtener_Ruta() As String
        Dim tx_Ruta_Archivo_Ini As String
        tx_Ruta_Archivo_Ini = System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase
        tx_Ruta_Archivo_Ini = System.IO.Path.GetDirectoryName(tx_Ruta_Archivo_Ini) & "\ConexionBD.ini"
        Return tx_Ruta_Archivo_Ini.Substring(6)
    End Function
    Public Shared Function ChrW(ByVal valor As Integer) As Char
        Return Convert.ToChar(valor.ToString)
    End Function

    Private Shared Function Left(ByVal cadena As String, ByVal length As Integer) As String
        If String.IsNullOrEmpty(cadena) Or length < 1 Then
            Return ""
        End If
        ' Comprobar que no nos pasamos
        If length > cadena.Length Then
            length = cadena.Length
        End If
        Return cadena.Substring(0, length)
    End Function

      


    Private Shared Function Leer_Archivo(ByVal tx_path_file_name As String, ByVal Section As String, ByVal Key As String, Optional ByVal strDefault As String = "") As String
        Dim v As Integer
        Dim strTemp As String = ""
        strTemp = strTemp.PadLeft(255, ChrW(0))
        v = GetPrivateProfileString(Section, Key, strDefault, strTemp, 255, tx_path_file_name)
        If v > 0 Then
            Return Left(strTemp, v)
        Else
            Return ""
        End If
    End Function

    Public Shared Function EncryptTripleDES(ByVal sIn As String, ByVal key As String) As String
        Dim DES As New TripleDESCryptoServiceProvider
        Dim hashMD5 As New MD5CryptoServiceProvider
        ' Compute the MD5 hash.
        DES.Key = hashMD5.ComputeHash(System.Text.ASCIIEncoding.ASCII.GetBytes(key))
        ' Set the cipher mode.
        DES.Mode = CipherMode.ECB
        ' Create the encryptor.
        Dim DESEncrypt As ICryptoTransform = DES.CreateEncryptor()
        ' Get a byte array of the string.
        Dim Buffer As Byte() = System.Text.ASCIIEncoding.ASCII.GetBytes(sIn)
        ' Transform and return the string.
        Return Convert.ToBase64String(DESEncrypt.TransformFinalBlock(Buffer, 0, Buffer.Length))
    End Function

    Public Shared Function DecryptTripleDES(ByVal sOut As String, ByVal key As String) As String
        Dim DES As New TripleDESCryptoServiceProvider
        Dim hashMD5 As New MD5CryptoServiceProvider

        ' Compute the MD5 hash.
        DES.Key = hashMD5.ComputeHash(System.Text.ASCIIEncoding.ASCII.GetBytes(key))
        ' Set the cipher mode.
        DES.Mode = CipherMode.ECB
        ' Create the decryptor.
        Dim DESDecrypt As ICryptoTransform = DES.CreateDecryptor()
        Dim Buffer As Byte() = Convert.FromBase64String(sOut)
        ' Transform and return the string.
        Return System.Text.ASCIIEncoding.ASCII.GetString(DESDecrypt.TransformFinalBlock(Buffer, 0, Buffer.Length))
    End Function

End Class
