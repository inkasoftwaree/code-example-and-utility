Option Strict On
Option Explicit On 
Imports System.IO
Imports System.Security.Cryptography
Imports System.Security.Permissions ' For RegistryPermission
Imports System.Text
Imports System.Globalization
Imports System
Imports System.DirectoryServices
Imports System.Collections
Imports System.Security.Principal
Imports System.Configuration
Imports System.Configuration.ConfigurationManager
Imports System.Reflection
Imports JNE.UTILITARIO.Funciones
Public Class UTILITARIO
#Region "public Constant Variables"
    Public ReadOnly Property ADPath() As String
        Get
            Try
                Return ConfigurationManager.AppSettings("ADPath").ToString 'obj.DecryptFromBase64String(AppSettings("ADPath").ToString, "28111975")
            Catch ex As Exception
                Throw ex
            End Try
        End Get
    End Property
    Public ReadOnly Property ADUser() As String
        Get
            Try
                Return ConfigurationManager.AppSettings("ADUser").ToString 'obj.DecryptFromBase64String(AppSettings("ADUser").ToString, "28111975")
            Catch ex As Exception
                Throw ex
            End Try
        End Get
    End Property
    Public ReadOnly Property ADPassword() As String
        Get
            Try
                Return ConfigurationManager.AppSettings("ADPassword").ToString 'obj.DecryptFromBase64String(AppSettings("ADPassword").ToString, "28111975")
            Catch ex As Exception
                Throw ex
            End Try
        End Get
    End Property
    Public ReadOnly Property ADUsersPath() As String
        Get
            Try
                Return ConfigurationManager.AppSettings("ADUsersPath").ToString 'obj.DecryptFromBase64String(AppSettings("ADUsersPath").ToString, "28111975")
            Catch ex As Exception
                Throw ex
            End Try
        End Get
    End Property
#End Region

#Region "private functions"
    Private Function GetDirectoryObject(ByVal UserName As String, ByVal Password As String) As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(ADPath, UserName, Password, AuthenticationTypes.Secure)
        Return oDE
    End Function
#End Region

#Region "Enums"
    Public Enum LoginResult
        LOGIN_OK = 0
        LOGIN_USER_DOESNT_EXIST
        LOGIN_USER_ACCOUNT_INACTIVE
        LOGIN_USUARIO_CUENTA_BLOQUEADA
        LOGIN_USUARIO_CUENTA_EXPIRADA
        LOGIN_USUARIO_CLAVE_INCORRECTA
        LOGIN_USUARIO_ERROR_DESCONOCIDO
    End Enum
    Friend Enum UserStatus
        Enable = 544
        Disable = 546
    End Enum
    Friend Enum GroupScope
        ADS_GROUP_TYPE_DOMAIN_LOCAL_GROUP = -2147483644
        ADS_GROUP_TYPE_GLOBAL_GROUP = -2147483646
        ADS_GROUP_TYPE_UNIVERSAL_GROUP = -2147483640
    End Enum
    Friend Enum ADAccountOptions
        UF_TEMP_DUPLICATE_ACCOUNT = 256
        UF_NORMAL_ACCOUNT = 512
        UF_INTERDOMAIN_TRUST_ACCOUNT = 2048
        UF_WORKSTATION_TRUST_ACCOUNT = 4096
        UF_SERVER_TRUST_ACCOUNT = 8192
        UF_DONT_EXPIRE_PASSWD = 65536
        UF_SCRIPT = 1
        UF_ACCOUNTDISABLE = 2
        UF_HOMEDIR_REQUIRED = 8
        UF_LOCKOUT = 16
        UF_PASSWD_NOTREQD = 32
        UF_PASSWD_CANT_CHANGE = 64
        UF_ACCOUNT_LOCKOUT = 16
        UF_ENCRYPTED_TEXT_PASSWORD_ALLOWED = 128
    End Enum
#End Region

#Region "Friend Functions"
    Friend Function GetUser(ByVal UserName As String, ByVal Password As String) As DirectoryEntry
        Dim de As DirectoryEntry = GetDirectoryObject(UserName, Password)
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=user)(sAMAccountName=" + UserName + "))"
        deSearch.SearchScope = SearchScope.Subtree
        Dim results As SearchResult = deSearch.FindOne()
        If Not (results Is Nothing) Then
            de = New DirectoryEntry(results.Path, ADUser, ADPassword, AuthenticationTypes.Secure)
            Return de
        Else
            Return Nothing
        End If
    End Function
    Friend Sub EnableUserAccount(ByVal oDE As DirectoryEntry)
        oDE.Properties("userAccountControl").Value = UserStatus.Enable
        oDE.CommitChanges()
        oDE.Close()
    End Sub
    Friend Function GetGroup(ByVal Name As String) As DirectoryEntry
        Dim de As DirectoryEntry = GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=group)(cn=" + Name + "))"
        deSearch.SearchScope = SearchScope.Subtree
        Dim results As SearchResult = deSearch.FindOne()
        If Not (results Is Nothing) Then
            de = New DirectoryEntry(results.Path, ADUser, ADPassword, AuthenticationTypes.Secure)
            Return de
        Else
            Return Nothing
        End If
    End Function
    Friend Sub DisableUserAccount(ByVal oDE As DirectoryEntry)
        oDE.Properties("userAccountControl").Value = UserStatus.Disable
        oDE.CommitChanges()
        oDE.Close()
    End Sub
    Friend Function GetDirectoryObject(ByVal DomainReference As String) As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(ADPath + DomainReference, ADUser, ADPassword, AuthenticationTypes.Secure)
        Return oDE
    End Function
    Friend Sub SetUserPassword(ByVal oDE As DirectoryEntry, ByVal Password As String)
        oDE.Invoke("SetPassword", New Object() {Password})
    End Sub
    Friend Function IsAccountActive(ByVal userAccountControl As Integer) As Boolean
        Dim userAccountControl_Disabled As Integer = Convert.ToInt32(ADAccountOptions.UF_ACCOUNTDISABLE)
        Dim flagExists As Integer = userAccountControl And userAccountControl_Disabled
        If flagExists > 0 Then
            Return False
        Else
            Return True
        End If
    End Function
    Friend Function GetLDAPDomain() As String
        Dim LDAPDomain As StringBuilder = New StringBuilder
        Dim serverName As String = "k2mega.local"
        Dim LDAPDC As String() = serverName.Split(CType(".", Char))
        Dim index As Integer = 0
        While index < LDAPDC.GetUpperBound(0) + 1
            LDAPDomain.Append("DC=" + LDAPDC(index))
            If index < LDAPDC.GetUpperBound(0) Then
                LDAPDomain.Append(",")
            End If
            index += 1
        End While
        Return LDAPDomain.ToString()
    End Function
    Friend Function GetDirectoryObjectByDistinguishedName(ByVal ObjectPath As String) As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(ObjectPath, ADUser, ADPassword, AuthenticationTypes.Secure)
        Return oDE
    End Function
    Friend Sub SetProperty(ByVal oDE As DirectoryEntry, ByVal PropertyName As String, ByVal PropertyValue As DateTime)
        If oDE.Properties.Contains(PropertyName) Then
            If PropertyValue = Nothing Then
                oDE.Properties(PropertyName)(0) = 0
            Else
                oDE.Properties(PropertyName)(0) = PropertyValue.ToFileTime.ToString
            End If
        Else
            oDE.Properties(PropertyName).Add(PropertyValue)
        End If
    End Sub
    Friend Sub SetProperty(ByVal oDE As DirectoryEntry, ByVal PropertyName As String, ByVal PropertyValue As String)
        If Not (PropertyValue = String.Empty) Then
            If oDE.Properties.Contains(PropertyName) Then
                oDE.Properties(PropertyName)(0) = PropertyValue
            Else
                oDE.Properties(PropertyName).Add(PropertyValue)
            End If
        End If
    End Sub
    Friend Function GetDirectoryObject() As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(ADPath, ADUser, ADPassword, AuthenticationTypes.Secure)
        Return oDE
    End Function
    Friend Shared Function GetProperty(ByVal oDE As DirectoryEntry, ByVal PropertyName As String) As Object
        If oDE.Properties.Contains(PropertyName) Then
            Return oDE.Properties(PropertyName)(0)
        Else
            Return String.Empty
        End If
    End Function

    Friend Function GetObjetXGUID(ByVal NO_GUID As String) As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(ADPath & "/<GUID=" & NO_GUID & ">", ADUser, ADPassword, AuthenticationTypes.Secure)
        'If oDE IsNot Nothing Then
        '    BE_UNI_ORGANIZACIONAL = Cargar(oDE)
        'End If
        Return oDE
    End Function

#End Region
    Public Function GetInt64FromLargeInteger(ByVal largeInteger As Object) As Long
        Dim lowPart As Integer
        Dim lBytes() As Byte
        Dim highPart As Integer
        Dim hBytes() As Byte
        Dim valBytes(7) As Byte

        Dim longVal As Long
        Dim largeIntType As Type

        largeIntType = largeInteger.GetType()

        Try
            highPart = CType(largeIntType.InvokeMember("HighPart", BindingFlags.GetProperty Or BindingFlags.Public, Nothing, largeInteger, Nothing), Integer)
            lowPart = CType(largeIntType.InvokeMember("LowPart", BindingFlags.GetProperty Or BindingFlags.Public, Nothing, largeInteger, Nothing), Integer)

            lBytes = BitConverter.GetBytes(lowPart)
            hBytes = BitConverter.GetBytes(highPart)

            lBytes.CopyTo(valBytes, 0)
            hBytes.CopyTo(valBytes, 4)

            longVal = BitConverter.ToInt64(valBytes, 0)

            Return longVal

        Catch e As MissingMethodException
            Throw New ArgumentException("Invalid COM object passed as parameter. Object must be IADsLargeInteger.", e)
        End Try
    End Function

    Friend Function AFecha(ByVal largeInteger As Object) As String
        Try
            If largeInteger.GetType.ToString = "System.DateTime" Then
                Return CType(largeInteger, DateTime).ToString("yyyyMMddHHmmss")
            ElseIf largeInteger.GetType.ToString = "System.Date" Then
                Return CType(largeInteger, Date).ToString("yyyyMMddHHmmss")
            End If

            Dim high, low As Int32
            Dim valBytes(7) As Byte
            Dim longInt As ActiveDs.IADsLargeInteger = CType(largeInteger, ActiveDs.IADsLargeInteger)
            low = longInt.LowPart
            high = longInt.HighPart
            BitConverter.GetBytes(low).CopyTo(valBytes, 0)
            BitConverter.GetBytes(high).CopyTo(valBytes, 4)
            Dim lngRes As Long = BitConverter.ToInt64(valBytes, 0)
            'DateTime newdt = new DateTime(2002, 10, 21, 11, 4, 5, 0);
            'de.Properties["TestTime"].Value = newdt;
            'de.CommitChanges();
            If lngRes = 0 Then
                Return Nothing
            Else

                Return DateTime.FromFileTime(lngRes).ToString("yyyyMMddHHmmss")
                '.ToString("dd/MM/yyy hh : mm : ss ttttt")
            End If
            'Microsoft.VisualBasic.Information.TypeName(largeInteger)
            'format( BitConverter.ToChar(valBytes, 0)
        Catch ex As Exception
            Return Nothing
        End Try
    End Function

End Class
