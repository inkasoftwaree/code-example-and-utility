Option Strict On
Option Explicit On 
Imports System
Imports System.DirectoryServices
Imports System.Collections.Generic
Imports System.Text
Imports System.Security.Principal
Imports System.Reflection
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class GRUPO
    Private Utility As UTILITARIO
#Region "friend Functions"
    Friend Function LoadByUser(ByVal DistinguishedName As String) As List(Of BE_GRUPO)
        Return GetGroups(DistinguishedName)
    End Function
#End Region

#Region "public procedure"
    Public Sub Update(ByVal BE_GRUPO As BE_GRUPO)
        Try
            Dim de As DirectoryEntry = Utility.GetGroup(BE_GRUPO.TX_NOMBRE)
            Utility.SetProperty(de, "DisplayName", BE_GRUPO.TX_NOMBRE_VISTA)
            Utility.SetProperty(de, "Description", BE_GRUPO.TX_DESCRIPCION)
            de.CommitChanges()
        Catch ex As Exception
            Throw New Exception("User cannot be updated" & ex.Message)
        End Try
    End Sub
#End Region

#Region "private Functions"
    Private Function GetGroups(ByVal DistinguishedName As String) As List(Of BE_GRUPO)
        Dim _de As DirectoryEntry = Utility.GetDirectoryObjectByDistinguishedName(DistinguishedName)
        Dim index As Integer
        Dim list As New List(Of BE_GRUPO)
        For index = 0 To _de.Properties("memberOf").Count - 1
            list.Add(Load(Utility.GetDirectoryObjectByDistinguishedName(Utility.ADPath & "/" & _de.Properties("memberOf")(index).ToString())))
        Next
        Return list
    End Function

    Private Function Load(ByVal de As DirectoryEntry) As BE_GRUPO
        Dim BE_GRUPO As New BE_GRUPO
        BE_GRUPO.TX_NOMBRE = Dame_Texto(UTILITARIO.GetProperty(de, "cn"))
        BE_GRUPO.TX_NOMBRE_VISTA = Dame_Texto(UTILITARIO.GetProperty(de, "DisplayName"))
        BE_GRUPO.TX_RUTA_DOMINIO = Utility.ADPath & "/" & Dame_Texto(UTILITARIO.GetProperty(de, "DistinguishedName"))
        BE_GRUPO.TX_DESCRIPCION = Dame_Texto(UTILITARIO.GetProperty(de, "Description"))
        BE_GRUPO.TX_NAT_GUID_GRUPO = Dame_Texto(de.NativeGuid)
        Return BE_GRUPO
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
