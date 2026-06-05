Option Strict On
Option Explicit On 
Imports System
Imports System.DirectoryServices
Imports System.Collections
Imports System.Text
Imports System.Security.Principal
Imports System.Reflection
Imports JNE.BE.ACTIVE_DIRECTORY
Public Class USUARIO

    Private Utility As UTILITARIO
    

#Region "friend Functions"
    Friend Function LoadByGroup(ByVal DistinguishedName As String) As ArrayList
        Return GetUsers(DistinguishedName)
    End Function
#End Region

#Region "public Functions"

    Public Sub Actualizar_Datos_Personales(ByVal BE_USUARIO As BE_USUARIO)
        Try
            Dim de As DirectoryEntry = GetDirectoyrObject(BE_USUARIO.TX_USUARIO)
            Utility.SetProperty(de, "givenName", BE_USUARIO.TX_NOMBRE)
            Utility.SetProperty(de, "initials", BE_USUARIO.TX_INICIALES)
            Utility.SetProperty(de, "sn", BE_USUARIO.TX_APELLIDO)
            Utility.SetProperty(de, "UserPrincipalName", BE_USUARIO.TX_NOM_PRINCIPAL)
            Utility.SetProperty(de, "PostalAddress", BE_USUARIO.TX_POSTAL)
            'Utility.SetProperty(de, "StreetAddress", MailingAddress)
            Utility.SetProperty(de, "HomePostalAddress", BE_USUARIO.TX_DIRECCION_PERSONAL)
            Utility.SetProperty(de, "Title", BE_USUARIO.TX_TITULO)
            Utility.SetProperty(de, "HomePhone", BE_USUARIO.TX_TELEFONO_PERSONAL)
            Utility.SetProperty(de, "TelephoneNumber", BE_USUARIO.TX_TELEFONO_OFICINA)
            Utility.SetProperty(de, "Mobile", BE_USUARIO.TX_CELULAR)
            Utility.SetProperty(de, "FacsimileTelephoneNumber", BE_USUARIO.TX_FAX)
            'Utility.SetProperty(de, "mail", Email)
            Utility.SetProperty(de, "Url", BE_USUARIO.TX_URL)
            Utility.SetProperty(de, "description", BE_USUARIO.TX_DESCRIPCION)

            de.CommitChanges()

        Catch ex As Exception
            Throw New Exception("User cannot be updated" & ex.Message)
        End Try
    End Sub


    Public Sub Actualizar_Cuenta(ByVal BE_USUARIO As BE_USUARIO)
        Try
            'Me.Fecha_Bloqueo_de_Cuenta()
            Dim de As DirectoryEntry = GetDirectoyrObject(BE_USUARIO.TX_USUARIO)
            Utility.SetProperty(de, "lockoutTime", BE_USUARIO.FE_BLOQUEO)
            Utility.SetProperty(de, "accountExpires", BE_USUARIO.FE_EXPIRACION)
            'ADUser.Fecha_Bloqueo_de_Cuenta = Utility.AFecha(Utility.GetProperty(de, "lockoutTime"))
            'ADUser.Fecha_Expiracion_de_Cuenta = Utility.AFecha(Utility.GetProperty(de, "accountExpires"))
            If BE_USUARIO.FL_CUENTA_ACTIVA = True Then
                de.Properties("userAccountControl")(0) = UTILITARIO.UserStatus.Enable
            Else
                de.Properties("userAccountControl")(0) = UTILITARIO.UserStatus.Disable
            End If
            de.CommitChanges()
        Catch ex As Exception
            Throw New Exception("User cannot be updated" & ex.Message)
        End Try
    End Sub

    Public Sub Update(ByVal BE_USUARIO As BE_USUARIO)
        Try
            Dim de As DirectoryEntry = GetDirectoyrObject(BE_USUARIO.TX_USUARIO)
            Utility.SetProperty(de, "givenName", BE_USUARIO.TX_NOMBRE)
            Utility.SetProperty(de, "initials", BE_USUARIO.TX_INICIALES)
            Utility.SetProperty(de, "sn", BE_USUARIO.TX_APELLIDO)
            Utility.SetProperty(de, "UserPrincipalName", BE_USUARIO.TX_NOM_PRINCIPAL)
            Utility.SetProperty(de, "PostalAddress", BE_USUARIO.TX_POSTAL)
            Utility.SetProperty(de, "StreetAddress", BE_USUARIO.TX_EMAIL_PERSONAL)
            Utility.SetProperty(de, "HomePostalAddress", BE_USUARIO.TX_DIRECCION_PERSONAL)
            Utility.SetProperty(de, "Title", BE_USUARIO.TX_TITULO)
            Utility.SetProperty(de, "HomePhone", BE_USUARIO.TX_TELEFONO_PERSONAL)
            Utility.SetProperty(de, "TelephoneNumber", BE_USUARIO.TX_TELEFONO_OFICINA)
            Utility.SetProperty(de, "Mobile", BE_USUARIO.TX_CELULAR)
            Utility.SetProperty(de, "FacsimileTelephoneNumber", BE_USUARIO.TX_FAX)
            Utility.SetProperty(de, "mail", BE_USUARIO.TX_EMAIL)
            Utility.SetProperty(de, "Url", BE_USUARIO.TX_URL)
            If BE_USUARIO.FL_CUENTA_ACTIVA = True Then
                de.Properties("userAccountControl")(0) = UTILITARIO.UserStatus.Enable
            Else
                de.Properties("userAccountControl")(0) = UTILITARIO.UserStatus.Disable
            End If
            de.CommitChanges()
        Catch ex As Exception
            Throw New Exception("User cannot be updated" & ex.Message)
        End Try
    End Sub
    Public Sub SetPassword(ByVal newPassword As String, ByVal TX_USUARIO As String)
        Try
            Dim de As DirectoryEntry = GetDirectoyrObject(TX_USUARIO)
            Utility.SetUserPassword(de, newPassword)
            de.CommitChanges()
        Catch ex As Exception
            Throw New Exception("User Password cannot be set" & ex.Message)
        End Try
    End Sub
#End Region

#Region "private Functions"
    Private Function GetDirectoyrObject(ByVal UserName As String) As DirectoryEntry
        Dim de As DirectoryEntry = Utility.GetDirectoryObject()
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=user)(sAMAccountName=" + UserName + "))"
        deSearch.SearchScope = SearchScope.Subtree
        Dim results As SearchResult = deSearch.FindOne()
        If Not (results Is Nothing) Then
            de = New DirectoryEntry(results.Path, Utility.ADUser, Utility.ADPassword, AuthenticationTypes.Secure)
            Return de
        Else
            Return Nothing
        End If
    End Function
    Private Function GetUsers(ByVal DistinguishedName As String) As ArrayList
        Dim _de As DirectoryEntry = Utility.GetDirectoryObjectByDistinguishedName(DistinguishedName)
        Dim index As Integer
        Dim list As New ArrayList
        For index = 0 To _de.Properties("member").Count - 1
            list.Add(Load(Utility.GetDirectoryObjectByDistinguishedName(Utility.ADPath & "/" & _de.Properties("member")(index).ToString())))
        Next
        Return list
    End Function
    Private Function Load(ByVal de As DirectoryEntry) As BE_USUARIO
        Dim _ITEM As New BE_USUARIO
        _ITEM.TX_NOMBRE = UTILITARIO.GetProperty(de, "givenName").ToString
        _ITEM.TX_INICIALES = UTILITARIO.GetProperty(de, "initials").ToString
        _ITEM.TX_APELLIDO = UTILITARIO.GetProperty(de, "sn").ToString
        _ITEM.TX_NOM_PRINCIPAL = UTILITARIO.GetProperty(de, "UserPrincipalName").ToString
        _ITEM.TX_POSTAL = UTILITARIO.GetProperty(de, "PostalAddress").ToString
        _ITEM.TX_EMAIL_PERSONAL = UTILITARIO.GetProperty(de, "StreetAddress").ToString
        _ITEM.TX_DIRECCION_PERSONAL = UTILITARIO.GetProperty(de, "HomePostalAddress").ToString
        _ITEM.TX_TITULO = UTILITARIO.GetProperty(de, "Title").ToString
        _ITEM.TX_TELEFONO_PERSONAL = UTILITARIO.GetProperty(de, "HomePhone").ToString
        _ITEM.TX_TELEFONO_OFICINA = UTILITARIO.GetProperty(de, "TelephoneNumber").ToString
        _ITEM.TX_CELULAR = UTILITARIO.GetProperty(de, "Mobile").ToString
        _ITEM.TX_FAX = UTILITARIO.GetProperty(de, "FacsimileTelephoneNumber").ToString
        _ITEM.TX_EMAIL = UTILITARIO.GetProperty(de, "mail").ToString
        _ITEM.TX_URL = UTILITARIO.GetProperty(de, "Url").ToString
        _ITEM.TX_USUARIO = UTILITARIO.GetProperty(de, "sAMAccountName").ToString
        _ITEM.TX_RUTA_DOMINIO = Utility.ADPath & "/" & UTILITARIO.GetProperty(de, "DistinguishedName").ToString
        _ITEM.FL_CUENTA_ACTIVA = Utility.IsAccountActive(Convert.ToInt32(UTILITARIO.GetProperty(de, "userAccountControl")))
        Return _ITEM
    End Function
    Private Function Load(ByVal deCollection As DirectoryEntries) As ArrayList
        Dim list As New ArrayList
        Dim de As DirectoryEntry

        For Each de In deCollection
            list.Add(Load(de))
        Next
        Return list
    End Function
#End Region

    Public Sub New()
        Utility = New UTILITARIO
    End Sub

    Protected Overrides Sub Finalize()
        Utility = Nothing
        MyBase.Finalize()
    End Sub
End Class



