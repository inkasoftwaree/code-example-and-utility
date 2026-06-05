Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_TIPO
    Inherits BL_BASE
    Private data As New DA_TIPO
    Public Function ADD(ByVal BE_TIPO As BE_TIPO) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cachePais")
            Return data.ADD(Nothing, BE_TIPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function EDIT(ByVal BE_TIPO As BE_TIPO) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cachePais")
            Return data.EDIT(Nothing, BE_TIPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function DEL(ByVal BE_TIPO As BE_TIPO) As Integer
        Try
            Return data.DEL(Nothing, BE_TIPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal BE_TIPO As BE_TIPO) As List(Of BE_TIPO)
        Dim _RESULTADO As New List(Of BE_TIPO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(CN, BE_TIPO)
            While dr.Read
                Dim _ITEM As New BE_TIPO
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_TIPO"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _ITEM.FL_DEFAULT = Dame_Texto(dr("FL_DEFAULT"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Function ID(ByVal BE_TIPO As BE_TIPO) As BE_TIPO
        Dim _ITEM As New BE_TIPO
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(CN, BE_TIPO)
            If dr.Read Then
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_TIPO"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.ID_GRUPO = Dame_Entero(dr("ID_GRUPO"))
                _ITEM.TX_GRUPO = Dame_Texto(dr("TX_GRUPO"))
                _ITEM.FL_DEFAULT = Dame_Texto(dr("FL_DEFAULT"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Function EDIT_EST(ByVal BE_TIPO As BE_TIPO) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cachePais")
            Return data.EDIT_EST(BE_TIPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST_ACTIVOS(ByVal BE_TIPO As BE_TIPO) As List(Of BE_TIPO)
        Dim _RESULTADO As New List(Of BE_TIPO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS(CN, BE_TIPO)
            While dr.Read
                Dim _ITEM As New BE_TIPO
                _ITEM.ID_TIPO = Dame_Entero(dr("ID_TIPO"))
                _ITEM.TX_TIPO = Dame_Texto(dr("TX_TIPO"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _ITEM.FL_DEFAULT = Dame_Texto(dr("FL_DEFAULT"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function
    Public Function fNombreGrupo(ByVal ID_GRUPO As Integer) As String
        If ID_GRUPO = 1 Then
            Return "Formato Material"
        ElseIf ID_GRUPO = 2 Then
            Return "Idioma"
        ElseIf ID_GRUPO = 3 Then
            Return "Forma de Aquisicion"
        ElseIf ID_GRUPO = 4 Then
            Return "Periodicidad"
        ElseIf ID_GRUPO = 5 Then
            Return "Ubicaciones"
        ElseIf ID_GRUPO = 11 Then
            Return "Paises"
        ElseIf ID_GRUPO = 12 Then
            Return "Tipo Documento"
        ElseIf ID_GRUPO = 8 Then
            Return "Secciones de Periodicos"
        Else
            Return ""
        End If
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_TIPO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	28/02/2012 Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function SET_DEFAULT(ByVal BE_TIPO As BE_TIPO) As Integer
        Try
            Return data.SET_DEFAULT(BE_TIPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub New()
        data = New DA_TIPO
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class