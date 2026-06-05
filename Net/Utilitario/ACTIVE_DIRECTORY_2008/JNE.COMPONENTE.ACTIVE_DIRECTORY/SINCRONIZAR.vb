Option Explicit On
Option Strict On
Imports System.Collections.Generic
Imports JNE.UTILITARIO, JNE.ACTIVE_DIRECTORY, JNE.BL.ACTIVE_DIRECTORY, JNE.BE.ACTIVE_DIRECTORY
Public Class SINCRONIZAR
    Public Sub pGrupo()
        Dim ADMINISTRADOR As New ADMINISTRADOR
        Dim BL_GRUPO As New BL_GRUPO
        Dim I As Integer = 0
        Try
            Dim GRUPO_COL As List(Of BE_GRUPO) = ADMINISTRADOR.LoadAllGroups
            BL_GRUPO.ALL_DEL(New BE_GRUPO)
            For I = 0 To GRUPO_COL.Count - 1
                Dim _ITEM As BE_GRUPO = GRUPO_COL.Item(I)
                If BL_GRUPO.ID(_ITEM).FL_ENCONTRADO = False Then
                    BL_GRUPO.ADD(_ITEM)
                Else
                    BL_GRUPO.EDIT(_ITEM)
                End If
                _ITEM.Dispose()
                _ITEM = Nothing
            Next
            GRUPO_COL.Clear()
            GRUPO_COL = Nothing
        Catch ex As Exception
            Throw ex
        Finally
            ADMINISTRADOR = Nothing
            BL_GRUPO.Dispose()
            BL_GRUPO = Nothing
        End Try
    End Sub

    Public Sub pArea()
        Dim UNIDAD_ORGANIZACIONAL As New UNIDAD_ORGANIZACIONAL
        Dim BL_UNIDAD_ORGANIZACIONAL As New BL_UNIDAD_ORGANIZACIONAL
        Dim I As Integer = 0
        Try
            Dim UNI_ORGANIZACIONAL_COL As List(Of BE_UNI_ORGANIZACIONAL) = UNIDAD_ORGANIZACIONAL.Leer_Unidades_Organizacionales
            BL_UNIDAD_ORGANIZACIONAL.ALL_DEL(New BE_UNI_ORGANIZACIONAL)
            For I = 0 To UNI_ORGANIZACIONAL_COL.Count - 1
                Dim _ITEM As BE_UNI_ORGANIZACIONAL = UNI_ORGANIZACIONAL_COL.Item(I)
                If BL_UNIDAD_ORGANIZACIONAL.ID(_ITEM).FL_ENCONTRADO = False Then
                    BL_UNIDAD_ORGANIZACIONAL.ADD(_ITEM)
                Else
                    BL_UNIDAD_ORGANIZACIONAL.EDIT(_ITEM)
                End If
                _ITEM.Dispose()
                _ITEM = Nothing
            Next I
        Catch ex As Exception
            Throw ex
        Finally
            UNIDAD_ORGANIZACIONAL = Nothing
            BL_UNIDAD_ORGANIZACIONAL.Dispose()
            BL_UNIDAD_ORGANIZACIONAL = Nothing
        End Try
    End Sub

    Public Sub pUsuario()
        Dim ADMINISTRADOR As New ADMINISTRADOR
        Dim BL_USUARIO As New BL_USUARIO
        Dim BL_GRUPO_USUARIO As New BL_GRUPO_USUARIO
        Try
            Dim I As Integer = 0
            Dim list As List(Of BE_USUARIO) = ADMINISTRADOR.LoadAllUsers
            BL_USUARIO.ALL_DEL(New BE_USUARIO)
            BL_GRUPO_USUARIO.ALL_DEL(New BE_USUARIO_GRUPO)
            For I = 0 To list.Count - 1
                Dim _ITEM As BE_USUARIO = list.Item(I)
                If BL_USUARIO.ID(_ITEM).FL_ENCONTRADO = False Then
                    BL_USUARIO.ADD(_ITEM)
                Else
                    BL_USUARIO.EDIT(_ITEM)
                End If
                pUsuarioGrupo(_ITEM)
                _ITEM.Dispose()
                _ITEM = Nothing
            Next
            list.Clear()
            list = Nothing
        Catch ex As Exception
            Throw ex
        Finally
            ADMINISTRADOR = Nothing
            BL_USUARIO.Dispose()
            BL_USUARIO = Nothing
            BL_GRUPO_USUARIO.Dispose()
            BL_GRUPO_USUARIO = Nothing
        End Try
    End Sub

    Private Sub pUsuarioGrupo(ByVal USUARIO As BE_USUARIO)
        Dim BL_GRUPO_USUARIO As New BL_GRUPO_USUARIO
        Dim I As Integer = 0
        Try
            For I = 0 To USUARIO.GRUPOS_COL.Count - 1
                Dim _ITEM As BE_GRUPO = USUARIO.GRUPOS_COL.Item(I)
                Dim BE_USUARIO_GRUPO As New BE_USUARIO_GRUPO
                BE_USUARIO_GRUPO.TX_NAT_GUID_GRUPO = _ITEM.TX_NAT_GUID_GRUPO
                BE_USUARIO_GRUPO.TX_NAT_GUID_USUARIO = USUARIO.TX_NAT_GUID_USUARIO
                BL_GRUPO_USUARIO.ADD(BE_USUARIO_GRUPO)
                BE_USUARIO_GRUPO.Dispose()
                BE_USUARIO_GRUPO = Nothing
                _ITEM.Dispose()
                _ITEM = Nothing
            Next
        Catch ex As Exception
            Throw ex
        Finally
            BL_GRUPO_USUARIO.Dispose()
            BL_GRUPO_USUARIO = Nothing
        End Try
    End Sub
End Class
