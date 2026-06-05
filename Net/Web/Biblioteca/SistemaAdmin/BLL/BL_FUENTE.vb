Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_FUENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_FUENTE
    Inherits BL_BASE
    Dim data As New DA_FUENTE
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal FUENTE As BE_FUENTE) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cacheFuente")
            Return data.ADD(Nothing, FUENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal FUENTE As BE_FUENTE) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cacheFuente")
            Return data.EDIT(Nothing, FUENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal FUENTE As BE_FUENTE) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cacheFuente")
            Return data.EDIT_EST(FUENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal FUENTE As BE_FUENTE) As Integer
        Try
            UTILITARIO.CACHE_MANAGER.Eliminar("cacheFuente")
            Return data.DEL(Nothing, FUENTE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal FUENTE As BE_FUENTE) As List(Of BE_FUENTE)
        Dim _RESULTADO As New List(Of BE_FUENTE)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(cn, FUENTE)
            While dr.Read
                Dim _ITEM As New BE_FUENTE
                _ITEM.ID_FUENTE = Dame_Entero(dr("ID_FUENTE"))
                _ITEM.TX_FUENTE = Dame_Texto(dr("TX_FUENTE"))
                _ITEM.ID_TIPO_FUENTE = Dame_Entero(dr("ID_TIPO_FUENTE"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVO(ByVal FUENTE As BE_FUENTE) As List(Of BE_FUENTE)
        Dim _RESULTADO As New List(Of BE_FUENTE)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVO(cn, FUENTE)
            While dr.Read
                Dim _ITEM As New BE_FUENTE
                _ITEM.ID_FUENTE = Dame_Entero(dr("ID_FUENTE"))
                _ITEM.TX_FUENTE = Dame_Texto(dr("TX_FUENTE"))
                _ITEM.ID_TIPO_FUENTE = Dame_Entero(dr("ID_TIPO_FUENTE"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="FUENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal FUENTE As BE_FUENTE) As BE_FUENTE
        Dim _ITEM As New BE_FUENTE
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, FUENTE)
            If dr.Read Then
                _ITEM.ID_FUENTE = Dame_Entero(dr("ID_FUENTE"))
                _ITEM.TX_FUENTE = Dame_Texto(dr("TX_FUENTE"))
                _ITEM.ID_TIPO_FUENTE = Dame_Entero(dr("ID_TIPO_FUENTE"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_FUENTE
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

End Class