Option Explicit On 
Option Strict On
Imports System
Imports System.DirectoryServices
Imports System.Collections
Imports System.Text
Imports System.Security.Principal
Imports System.Reflection
Imports JNE.BE.ACTIVE_DIRECTORY
Imports JNE.UTILITARIO.Funciones
Public Class UNIDAD_ORGANIZACIONAL
    Private UTILITARIO As UTILITARIO
#Region "friend Functions"

    Friend Function Leer_Unidad_Organizacional(ByVal de As DirectoryEntry) As String
        Dim de_ As DirectoryEntry = de.Parent
        If de_.SchemaClassName.ToString.Trim = "organizationalUnit" Then
            Return de_.NativeGuid
        Else
            Return ""
        End If
    End Function

    Friend Function Leer_Unidades_Organizacionales(ByVal de As DirectoryEntry, ByVal list As ArrayList) As ArrayList
        If de.SchemaClassName.ToString.Trim = "organizationalUnit" Then
            Dim BE_UNI_ORGANIZACIONAL As New BE_UNI_ORGANIZACIONAL
            BE_UNI_ORGANIZACIONAL.TX_NOMBRE = de.Name
            BE_UNI_ORGANIZACIONAL.TX_NAT_GUID_PADRE = de.NativeGuid
            BE_UNI_ORGANIZACIONAL.TX_RUTA_DOMINIO = UTILITARIO.ADPath & "/" & UTILITARIO.GetProperty(de, "DistinguishedName").ToString
            list.Add(BE_UNI_ORGANIZACIONAL)
        End If
        Dim de_ As DirectoryEntry = de.Parent
        If Not de.SchemaClassName.ToString.Trim = "domainDNS" Then
            Leer_Unidades_Organizacionales(de_, list)
        End If
        Return list
    End Function

    Friend Function Cargar_x_Usuario(ByVal de As DirectoryEntry) As ArrayList
        Dim list As New ArrayList
        Return Leer_Unidades_Organizacionales(de, list)
    End Function
#End Region

#Region "private Functions"
    Public Shared Function Guid2OctetString(ByVal objectGuid As String) As String
        Dim guid As System.Guid = New Guid(objectGuid)
        Dim byteGuid() As Byte = guid.ToByteArray()
        Dim queryGuid As String = ""
        For Each b As Byte In byteGuid
            queryGuid &= "\" & b.ToString("x2")
        Next b
        Return queryGuid
    End Function
    Public Function GetUnidadOrganizacionalXGUID(ByVal NO_GUID As String) As BE_UNI_ORGANIZACIONAL
        Dim BE_UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL = Nothing
        Dim oDE As DirectoryEntry = UTILITARIO.GetObjetXGUID(NO_GUID)
        If oDE IsNot Nothing Then
            BE_UNI_ORGANIZACIONAL = Cargar(oDE)
        End If
        Return BE_UNI_ORGANIZACIONAL
    End Function
    


    Public Function Leer_Unidades_Organizacionales() As List(Of BE_UNI_ORGANIZACIONAL)
        Dim objDirEnt As DirectoryEntry = UTILITARIO.GetDirectoryObject()
        Dim mySearcher As DirectorySearcher = New DirectorySearcher(objDirEnt)
        mySearcher.Filter = "(objectCategory=organizationalUnit)"
        Dim list As New List(Of BE_UNI_ORGANIZACIONAL)
        For Each result As SearchResult In mySearcher.FindAll()
            list.Add(Cargar(New DirectoryEntry(result.Path, UTILITARIO.ADUser, UTILITARIO.ADPassword, AuthenticationTypes.Secure)))
        Next
        Return list
    End Function


    Private Shared Function Cargar(ByVal de As DirectoryEntry) As BE_UNI_ORGANIZACIONAL
        Dim BE_UNI_ORGANIZACIONAL As New BE_UNI_ORGANIZACIONAL
        BE_UNI_ORGANIZACIONAL.TX_NOMBRE = UTILITARIO.GetProperty(de, "name").ToString
        BE_UNI_ORGANIZACIONAL.TX_RUTA_DOMINIO = UTILITARIO.GetProperty(de, "DistinguishedName").ToString
        BE_UNI_ORGANIZACIONAL.TX_NAT_GUID_UNI_ORGANIZACIONAL = de.NativeGuid.ToString
        BE_UNI_ORGANIZACIONAL.TX_DESCRIPCION = UTILITARIO.GetProperty(de, "Description").ToString

        'For Each d As Object In de.Properties

        '    Dim o As Object = d
        'Next

        Dim de_ As DirectoryEntry = de.Parent
        BE_UNI_ORGANIZACIONAL.TX_NAT_GUID_PADRE = de_.NativeGuid

        Dim nu_indicador, nu_ocurrencias As Integer
        Dim tx_nivel As String = BE_UNI_ORGANIZACIONAL.TX_RUTA_DOMINIO
        nu_indicador = 1
        nu_ocurrencias = 0
        While nu_indicador <> 0
            nu_indicador = Microsoft.VisualBasic.InStr(tx_nivel, "OU=")
            tx_nivel = tx_nivel.Substring(nu_indicador + 3)
            If nu_indicador = 0 Then
                Exit While
            End If
            nu_ocurrencias = nu_ocurrencias + 1
            'BE_UNI_ORGANIZACIONAL.TX_RUTA_UNIDAD_ORGANIZACIONAL =tx_nivel.Substring(NU
        End While
        BE_UNI_ORGANIZACIONAL.ID_NIVEL = nu_ocurrencias
        Return BE_UNI_ORGANIZACIONAL
    End Function

#End Region

    Public Sub New()
        UTILITARIO = New UTILITARIO
    End Sub

    Protected Overrides Sub Finalize()
        UTILITARIO = Nothing
        MyBase.Finalize()
    End Sub
End Class
