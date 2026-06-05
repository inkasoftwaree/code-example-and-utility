Option Explicit On
Option Strict On
Imports System.DirectoryServices
Imports System.Configuration.ConfigurationManager
Public Class ACTIVE_DIRECTORY
    Friend Shared Function GetDirectoryObject(ByVal UserName As String) As DirectoryEntry
        Dim oDE As DirectoryEntry
        oDE = New DirectoryEntry(AppSettings("ADPath"), AppSettings("ADUser"), AppSettings("ADPassword"), AuthenticationTypes.Secure)
        Return oDE
    End Function
    Friend Shared Function GetUser(ByVal UserName As String) As DirectoryEntry
        Dim de As DirectoryEntry = GetDirectoryObject(UserName)
        Dim deSearch As DirectorySearcher = New DirectorySearcher
        deSearch.SearchRoot = de
        deSearch.Filter = "(&(objectClass=user)(sAMAccountName=" + UserName + "))"
        deSearch.SearchScope = SearchScope.Subtree
        Dim results As SearchResult = deSearch.FindOne()
        If Not (results Is Nothing) Then
            de = New DirectoryEntry(results.Path, AppSettings("ADUser"), AppSettings("ADPassword"), AuthenticationTypes.Secure)
            Return de
        Else
            Return Nothing
        End If
    End Function

    Public Shared Function IsUserValid(ByVal UserName As String) As Boolean
        Try
            Dim deUser As DirectoryEntry = GetUser(UserName)
            deUser.Close()
            Return True
        Catch generatedExceptionVariable As Exception
            Return False
        End Try
    End Function
End Class
