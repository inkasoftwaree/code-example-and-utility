Option Strict On
Option Explicit On 
Imports System
Imports System.DirectoryServices
Imports System.Collections.Generic
Imports System.Text
Imports System.Security.Principal
Imports JNE.UTILITARIO.Funciones
Imports JNE.BE.ACTIVE_DIRECTORY

Public Class ADMINISTRADOR
    Private utility As UTILITARIO
    'Private _instance As ADManager


    'Public ReadOnly Property Instance() As ADManager
    '    Get
    '        If _instance Is Nothing Then
    '            _instance = New ADManager
    '        End If
    '        Return _instance
    '    End Get
    'End Property

#Region "private Properties"
    'Private Function Load(ByVal deCollection As DirectoryEntries) As ArrayList
    '    Dim list As New ArrayList
    '    Dim de As DirectoryEntry

    '    For Each de In deCollection
    '        list.Add(Load(de))
    '    Next
    '    Return list
    'End Function
    Private Function Load(ByVal seCollection As SearchResultCollection) As List(Of BE_USUARIO)
        'Dim list As New ArrayList
        Dim lis_usuario As New List(Of BE_USUARIO)
        Using results As SearchResultCollection = seCollection
            For Each result As SearchResult In results
                Dim directoryEntry As DirectoryEntry = result.GetDirectoryEntry

                lis_usuario.Add(Load(directoryEntry))
            Next
        End Using

        Return lis_usuario
    End Function
    Private Function LoadGroup(ByVal seCollection As SearchResultCollection) As List(Of BE_GRUPO)
        Dim list As New List(Of BE_GRUPO)
        Dim se As SearchResult
        For Each se In seCollection
            list.Add(LoadGroup(New DirectoryEntry(se.Path, utility.ADUser, utility.ADPassword, AuthenticationTypes.Secure)))
        Next
        Return list
    End Function
    Private Function LoadGroup(ByVal de As DirectoryEntry) As BE_GRUPO
        Dim BE_GRUPO As New BE_GRUPO
        BE_GRUPO.TX_NOMBRE = UTILITARIO.GetProperty(de, "cn").ToString
        BE_GRUPO.TX_NOMBRE_VISTA = UTILITARIO.GetProperty(de, "DisplayName").ToString
        BE_GRUPO.TX_RUTA_DOMINIO = utility.ADPath & "/" & UTILITARIO.GetProperty(de, "DistinguishedName").ToString
        BE_GRUPO.TX_DESCRIPCION = UTILITARIO.GetProperty(de, "Description").ToString
        BE_GRUPO.TX_NAT_GUID_GRUPO = de.NativeGuid
        Return BE_GRUPO
    End Function

    Public Sub pDesbloquearCuentaUsuarioXGUID(ByVal NO_GUID_USUARIO As String)
        Dim dateEmpty As Date = Nothing
        Dim oDE As DirectoryEntry = utility.GetObjetXGUID(NO_GUID_USUARIO)
        If oDE IsNot Nothing Then
            utility.SetProperty(oDE, "lockoutTime", dateEmpty)
            oDE.CommitChanges()
        End If
    End Sub

    Private Function GetUsers() As SearchResultCollection
        Try
            Dim de As DirectoryEntry = utility.GetDirectoryObject()
            Dim deSearch As DirectorySearcher = New DirectorySearcher
            'deSearch.SizeLimit = 5000
            deSearch.PageSize = 500
            Dim t As New TimeSpan(0, 0, 1000)
            deSearch.ServerTimeLimit = t
            deSearch.ClientTimeout = t
            deSearch.SearchRoot = de
            deSearch.Filter = "(&(objectClass=user)(objectCategory=person))"
            deSearch.SearchScope = SearchScope.Subtree
            Return deSearch.FindAll()
        Catch ex As Exception
            Throw ex
        End Try
        Return Nothing
    End Function

    Private Function GetGroups() As SearchResultCollection
        Dim de As DirectoryEntry = utility.GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=group))"
        Return deSearch.FindAll()
    End Function

    Private Function GetUser(ByVal UserName As String) As DirectoryEntry
        Dim de As DirectoryEntry = utility.GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        '"(&(objectCategory=person)(objectClass=user)(name="   & LoginName & "))"
        deSearch.Filter = "(&(objectClass=user)(sAMAccountName=" + UserName + "))"
        'deSearch.Filter = "(&(objectCategory=organizationalPerson )(objectClass=user)(sAMAccountName=" & UserName & "))"
        deSearch.SearchScope = SearchScope.Subtree
        Dim results As SearchResult = deSearch.FindOne()
        If Not (results Is Nothing) Then
            de = New DirectoryEntry(results.Path, utility.ADUser, utility.ADPassword, AuthenticationTypes.Secure)
            Return de
        Else
            Return Nothing
        End If
    End Function

    Private Function Load(ByVal de As DirectoryEntry) As BE_USUARIO

        Dim BE_USUARIO As New BE_USUARIO
        BE_USUARIO.FL_ENCONTRADO = False

        'Dim a As PropertyCollection = de.Properties.PropertyNames
        Try


            If Not de Is Nothing Then

                'Sirve para dar seguimiento a las Porpiedades de los Objetos
                'Dim tx As String = ""
                'For Each key As String In de.Properties.PropertyNames

                '    tx = tx & "*----*----*-----*----*------*----*------*" & Microsoft.VisualBasic.vbNewLine & Microsoft.VisualBasic.vbNewLine



                '    Dim sPropertyValues As String = String.Empty

                '    ' now loop through all the values in the property;
                '    ' can be a multi-value property
                '    For Each Value As Object In de.Properties(key)
                '        sPropertyValues += Convert.ToString(Value) + ";"
                '        ' cut off the separator at the end of the value list
                '        sPropertyValues = sPropertyValues.Substring(0, sPropertyValues.Length - 1)
                '        ' now add the property info to the property list
                '        tx = tx + key + "=" + Value.ToString & Microsoft.VisualBasic.vbNewLine & Microsoft.VisualBasic.vbNewLine
                '        Debug.WriteLine(key + "=" + sPropertyValues)
                '    Next
                'Next

                BE_USUARIO.FL_ENCONTRADO = True

                'USUARIO.Muestra_Nombre = Convert.ToString(AD_Utilitario.GetProperty(de, "displayName"))

                BE_USUARIO.TX_NOMBRE = Dame_Texto(UTILITARIO.GetProperty(de, "givenName"))
                BE_USUARIO.TX_INICIALES = Dame_Texto(UTILITARIO.GetProperty(de, "initials"))
                BE_USUARIO.TX_APELLIDO = Dame_Texto(UTILITARIO.GetProperty(de, "sn"))

                BE_USUARIO.TX_NAME = Dame_Texto(UTILITARIO.GetProperty(de, "name"))

                BE_USUARIO.NU_CLAVES_INCORRECTAS = Dame_Entero((UTILITARIO.GetProperty(de, "badPwdCount")))    'badPwdCount = 7 ' nuevas
                BE_USUARIO.NU_LOGEADAS = Dame_Entero(UTILITARIO.GetProperty(de, "logonCount"))    'logonCo ' nuevas


                BE_USUARIO.TX_NOM_PRINCIPAL = Dame_Texto(UTILITARIO.GetProperty(de, "UserPrincipalName"))
                BE_USUARIO.TX_POSTAL = Dame_Texto(UTILITARIO.GetProperty(de, "PostalAddress"))
                BE_USUARIO.TX_EMAIL_PERSONAL = Dame_Texto(UTILITARIO.GetProperty(de, "StreetAddress"))
                BE_USUARIO.TX_DIRECCION_PERSONAL = Dame_Texto(UTILITARIO.GetProperty(de, "HomePostalAddress"))
                BE_USUARIO.TX_TITULO = Dame_Texto(UTILITARIO.GetProperty(de, "Title"))
                BE_USUARIO.TX_TELEFONO_PERSONAL = Dame_Texto(UTILITARIO.GetProperty(de, "HomePhone"))
                BE_USUARIO.TX_TELEFONO_OFICINA = Dame_Texto(UTILITARIO.GetProperty(de, "TelephoneNumber"))
                BE_USUARIO.TX_CELULAR = Dame_Texto(UTILITARIO.GetProperty(de, "Mobile"))
                BE_USUARIO.TX_FAX = Dame_Texto(UTILITARIO.GetProperty(de, "FacsimileTelephoneNumber"))
                BE_USUARIO.TX_EMAIL = Dame_Texto(UTILITARIO.GetProperty(de, "mail"))
                BE_USUARIO.TX_URL = Dame_Texto(UTILITARIO.GetProperty(de, "Url"))
                'BE_USUARIO.TX_.Department = UTILITARIO.GetProperty(de, "department").ToString

                'If Utility.GetProperty(de, "sAMAccountName").ToString = "oeie" Then
                '    Dim o As String = ""
                'End If
                'Dim i As Object = de.Invoke("Get", New Object() {"PasswordExpired"})
                BE_USUARIO.TX_USUARIO = Dame_Texto(UTILITARIO.GetProperty(de, "sAMAccountName"))
                BE_USUARIO.TX_RUTA_DOMINIO = utility.ADPath & "/" & Dame_Texto(UTILITARIO.GetProperty(de, "DistinguishedName"))
                BE_USUARIO.TX_NAT_GUID_USUARIO = Dame_Texto(de.NativeGuid)
                'Dim tx_DistinguishedName As String = Utility.GetProperty(de, "DistinguishedName").ToString
                'Microsoft.VisualBasic.InStr(USUARIO.DistinguishedName, "UO=", CompareMethod.Text)
                'USUARIO.DistinguishedName.Substring(USUARIO.DistinguishedName.LastIndexOf("OU=") + 3)
                BE_USUARIO.TX_DESCRIPCION = Dame_Texto(UTILITARIO.GetProperty(de, "description"))
                'Dim a As Object = Utility.GetProperty(de, "maxPwdAge").ToString
                'Dim b As Object = Utility.GetProperty(de, "userAccountControl").ToString
                BE_USUARIO.FL_CUENTA_ACTIVA = utility.IsAccountActive(Convert.ToInt32(Microsoft.VisualBasic.IIf(UTILITARIO.GetProperty(de, "userAccountControl") Is String.Empty, 0, UTILITARIO.GetProperty(de, "userAccountControl"))))
                BE_USUARIO.FE_BLOQUEO = utility.AFecha(UTILITARIO.GetProperty(de, "lockoutTime"))
                BE_USUARIO.FE_EXPIRACION = utility.AFecha(UTILITARIO.GetProperty(de, "accountExpires"))
                BE_USUARIO.FE_ULTIMO_ACCESO = utility.AFecha(UTILITARIO.GetProperty(de, "lastlogon"))
                'BE_USUARIO.fe .FECHA_ULTIMO_INGRESO_HEREDADO = utility.AFecha(UTILITARIO.GetProperty(de, "lastLogonTimestamp"))
                BE_USUARIO.FE_ULTIMO_CAMBIO_CLAVE = utility.AFecha(UTILITARIO.GetProperty(de, "pwdLastSet"))
                BE_USUARIO.FE_ULTIMA_SALIDA = utility.AFecha(UTILITARIO.GetProperty(de, "lastLogoff"))
                BE_USUARIO.FE_INGRESO = utility.AFecha(UTILITARIO.GetProperty(de, "whenCreated"))
                BE_USUARIO.FE_EDICION = utility.AFecha(UTILITARIO.GetProperty(de, "whenChanged"))
                'BE_USUARIO.fe .FECHA_ULTIMO_CLAVE_INCORRECTO = utility.AFecha(UTILITARIO.GetProperty(de, "badPasswordTime"))
                'If USUARIO.UserName = "jabregu" Then
                '    Dim o As String = ""
                'End If
                Dim Unidad_Organizacional As New UNIDAD_ORGANIZACIONAL
                BE_USUARIO.TX_NAT_GUID_UNI_ORGANIZACIONAL = Dame_Texto(Unidad_Organizacional.Leer_Unidad_Organizacional(de))
                Unidad_Organizacional = Nothing
                Dim GRUPO As New GRUPO
                BE_USUARIO.GRUPOS_COL = GRUPO.LoadByUser(BE_USUARIO.TX_RUTA_DOMINIO)
                GRUPO = Nothing
            End If
            Return BE_USUARIO
        Catch ex As Exception
            Throw ex
        End Try
    End Function




    Private Function AddGroup(ByVal BE_GRUPO As BE_GRUPO) As DirectoryEntry
        'ByVal Name As String, ByVal DisplayName As String, ByVal DistinguishedName As String, ByVal Description As String

        Dim RootDSE As String
        Dim DSESearcher As System.DirectoryServices.DirectorySearcher = New System.DirectoryServices.DirectorySearcher
        Try
            RootDSE = DSESearcher.SearchRoot.Path
            RootDSE = RootDSE.Insert(7, utility.ADUsersPath)
            Dim myDE As System.DirectoryServices.DirectoryEntry = New DirectoryEntry(RootDSE)
            Dim myEntries As DirectoryEntries = myDE.Children
            Dim myDirectoryEntry As System.DirectoryServices.DirectoryEntry = myEntries.Add("CN=" + BE_GRUPO.TX_NOMBRE, "Group")
            utility.SetProperty(myDirectoryEntry, "cn", BE_GRUPO.TX_NOMBRE)
            utility.SetProperty(myDirectoryEntry, "DisplayName", BE_GRUPO.TX_NOMBRE_VISTA)
            utility.SetProperty(myDirectoryEntry, "Description", BE_GRUPO.TX_DESCRIPCION)
            utility.SetProperty(myDirectoryEntry, "sAMAccountName", BE_GRUPO.TX_NOMBRE)
            utility.SetProperty(myDirectoryEntry, "groupType", CType(UTILITARIO.GroupScope.ADS_GROUP_TYPE_GLOBAL_GROUP, String))
            myDirectoryEntry.CommitChanges()
            myDirectoryEntry = utility.GetGroup(BE_GRUPO.TX_NOMBRE)
            Return myDirectoryEntry
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function Add(ByVal BE_USUARIO As BE_USUARIO) As DirectoryEntry
        'ByVal FirstName As String, ByVal MiddleInitial As String, ByVal LastName As String, ByVal UserPrincipalName As String, ByVal PostalAddress As String, ByVal MailingAddress As String, ByVal ResidentialAddress As String, ByVal Title As String, ByVal HomePhone As String, ByVal OfficePhone As String, ByVal Mobile As String, ByVal Fax As String, ByVal Email As String, ByVal Url As String, ByVal UserName As String, ByVal Password As String, ByVal DistinguishedName As String, ByVal IsAccountActive As Boolean


        Dim RootDSE As String
        Dim DSESearcher As System.DirectoryServices.DirectorySearcher = New System.DirectoryServices.DirectorySearcher
        Try
            RootDSE = DSESearcher.SearchRoot.Path
            RootDSE = RootDSE.Insert(7, utility.ADUsersPath)
            Dim myDE As System.DirectoryServices.DirectoryEntry = New DirectoryEntry(RootDSE)
            Dim myEntries As DirectoryEntries = myDE.Children
            Dim myDirectoryEntry As System.DirectoryServices.DirectoryEntry = myEntries.Add("CN=" + BE_USUARIO.TX_USUARIO, "user")
            utility.SetProperty(myDirectoryEntry, "givenName", BE_USUARIO.TX_NOMBRE)
            utility.SetProperty(myDirectoryEntry, "initials", BE_USUARIO.TX_INICIALES)
            utility.SetProperty(myDirectoryEntry, "sn", BE_USUARIO.TX_APELLIDO)
            If BE_USUARIO.TX_NOM_PRINCIPAL <> "" Then
                utility.SetProperty(myDirectoryEntry, "UserPrincipalName", BE_USUARIO.TX_NOM_PRINCIPAL)
            Else
                utility.SetProperty(myDirectoryEntry, "UserPrincipalName", BE_USUARIO.TX_USUARIO)
            End If
            utility.SetProperty(myDirectoryEntry, "PostalAddress", BE_USUARIO.TX_POSTAL)
            utility.SetProperty(myDirectoryEntry, "StreetAddress", BE_USUARIO.TX_EMAIL_PERSONAL)
            utility.SetProperty(myDirectoryEntry, "HomePostalAddress", BE_USUARIO.TX_DIRECCION_PERSONAL)
            utility.SetProperty(myDirectoryEntry, "Title", BE_USUARIO.TX_TITULO)
            utility.SetProperty(myDirectoryEntry, "HomePhone", BE_USUARIO.TX_TELEFONO_PERSONAL)
            utility.SetProperty(myDirectoryEntry, "TelephoneNumber", BE_USUARIO.TX_TELEFONO_OFICINA)
            utility.SetProperty(myDirectoryEntry, "Mobile", BE_USUARIO.TX_CELULAR)
            utility.SetProperty(myDirectoryEntry, "FacsimileTelephoneNumber", BE_USUARIO.TX_FAX)
            utility.SetProperty(myDirectoryEntry, "mail", BE_USUARIO.TX_EMAIL)
            utility.SetProperty(myDirectoryEntry, "Url", BE_USUARIO.TX_URL)
            utility.SetProperty(myDirectoryEntry, "sAMAccountName", BE_USUARIO.TX_USUARIO)
            utility.SetProperty(myDirectoryEntry, "UserPassword", BE_USUARIO.TX_cLAVE)
            myDirectoryEntry.Properties("userAccountControl").Value = UTILITARIO.UserStatus.Enable
            myDirectoryEntry.CommitChanges()
            myDirectoryEntry = GetUser(BE_USUARIO.TX_USUARIO)
            utility.SetUserPassword(myDirectoryEntry, BE_USUARIO.TX_CLAVE)
            Return myDirectoryEntry
        Catch ex As Exception
            Throw ex
        End Try
    End Function

#End Region
#Region "public Properties"
    Public Function LoadUser(ByVal userName As String) As BE_USUARIO
        Return Load(GetUser(userName))
    End Function
    Public Function LoadGroup(ByVal GroupName As String) As BE_GRUPO
        Return LoadGroup(utility.GetGroup(GroupName))
    End Function
    Public Function LoadAllUsers() As List(Of BE_USUARIO)
        'Return GetUsers()
        Return Load(GetUsers())
    End Function

    Public Function LoadAllGroups() As List(Of BE_GRUPO)
        Return LoadGroup(GetGroups())
    End Function
    Public Function CreateUSUARIO(ByVal BE_USUARIO As BE_USUARIO) As BE_USUARIO
        Return Load(Add(BE_USUARIO))
    End Function
    Public Function CreateADGroup(ByVal BE_GRUPO As BE_GRUPO) As BE_GRUPO
        Return LoadGroup(AddGroup(BE_GRUPO))
    End Function
    Public Sub AddUserToGroup(ByVal UserDistinguishedName As String, ByVal GroupDistinguishedName As String)
        Dim oGroup As DirectoryEntry = utility.GetDirectoryObjectByDistinguishedName(GroupDistinguishedName)
        oGroup.Invoke("Add", New Object() {UserDistinguishedName})
        oGroup.Close()
    End Sub
    Public Sub RemoveUserFromGroup(ByVal UserDistinguishedName As String, ByVal GroupDistinguishedName As String)
        Dim oGroup As DirectoryEntry = utility.GetDirectoryObjectByDistinguishedName(GroupDistinguishedName)
        oGroup.Invoke("Remove", New Object() {UserDistinguishedName})
        oGroup.Close()
    End Sub
    Public Sub DisableUserAccount(ByVal UserName As String)
        utility.DisableUserAccount(GetUser(UserName))
    End Sub
    Public Sub EnableUserAccount(ByVal UserName As String)
        utility.EnableUserAccount(GetUser(UserName))
    End Sub
    Public Sub DeleteUserAccount(ByVal UserName As String)

        Dim de As DirectoryEntry = GetUser(UserName)
        de.DeleteTree()
        de.CommitChanges()
    End Sub
    Public Sub DeleteGroupAccount(ByVal GroupName As String)
        Dim de As DirectoryEntry = utility.GetGroup(GroupName)
        de.DeleteTree()
        de.CommitChanges()
    End Sub
    Public Function IsUserValid(ByVal UserName As String, ByVal Password As String) As Boolean
        Try
            Dim deUser As DirectoryEntry = utility.GetUser(UserName, Password)
            deUser.Close()
            Return True
        Catch generatedExceptionVariable As Exception
            Return False
        End Try
    End Function



    Public Function UserExists(ByVal UserName As String) As Boolean
        Dim de As DirectoryEntry = utility.GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=user) (cn=" + UserName + "))"
        Dim results As SearchResultCollection = deSearch.FindAll()
        If results.Count = 0 Then
            Return False
        Else
            Return True
        End If
    End Function

    Public Function GroupExists(ByVal GroupName As String) As Boolean
        Dim de As DirectoryEntry = utility.GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=group) (cn=" + GroupName + "))"
        Dim results As SearchResultCollection = deSearch.FindAll()
        If results.Count = 0 Then
            Return False
        Else
            Return True
        End If
    End Function
    Public Function Login(ByVal UserName As String, ByVal Password As String) As UTILITARIO.LoginResult
        If IsUserValid(UserName, Password) Then
            Return UTILITARIO.LoginResult.LOGIN_OK
        Else
            Dim ADMINISTRADOR As New ADMINISTRADOR
            Dim BE_USUARIO As BE_USUARIO = ADMINISTRADOR.LoadUser(UserName)

            If BE_USUARIO.FL_ENCONTRADO = True Then
                If BE_USUARIO.FL_CUENTA_ACTIVA = False Then
                    Return UTILITARIO.LoginResult.LOGIN_USER_ACCOUNT_INACTIVE
                End If
                If Not BE_USUARIO.FE_EXPIRACION = Nothing Then
                    If BE_USUARIO.FE_EXPIRACION < Date.Now.ToString("yyyyMMddHHmiss") Then
                        Return UTILITARIO.LoginResult.LOGIN_USUARIO_CUENTA_EXPIRADA
                    End If
                End If
                If Not BE_USUARIO.FE_BLOQUEO = Nothing Then
                    Return UTILITARIO.LoginResult.LOGIN_USUARIO_CUENTA_BLOQUEADA
                End If
                Return UTILITARIO.LoginResult.LOGIN_USUARIO_CLAVE_INCORRECTA
            Else
                Return UTILITARIO.LoginResult.LOGIN_USER_DOESNT_EXIST
            End If
        End If

    End Function

#End Region

    Protected Overrides Sub Finalize()
        utility = Nothing
        MyBase.Finalize()
    End Sub

    Public Sub New()
        utility = New UTILITARIO
    End Sub
End Class



