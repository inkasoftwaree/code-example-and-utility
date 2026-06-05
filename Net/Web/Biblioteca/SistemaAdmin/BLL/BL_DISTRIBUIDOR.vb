Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_DISTRIBUIDOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_DISTRIBUIDOR
    Inherits BL_BASE
    Private data As New DA_DISTRIBUIDOR
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheDistribuidor")
            Return data.ADD(Nothing, BE_DISTRIBUIDOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheDistribuidor")
            Return data.EDIT(Nothing, BE_DISTRIBUIDOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function



    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheDistribuidor")
            Return data.DEL(Nothing, BE_DISTRIBUIDOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/09/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Try
            System.Web.HttpContext.Current.Cache.Remove("cacheDistribuidor")
            Return data.EDIT_EST(BE_DISTRIBUIDOR)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As List(Of BE_DISTRIBUIDOR)
        Dim _RESULTADO As New List(Of BE_DISTRIBUIDOR)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(cn, BE_DISTRIBUIDOR)
            While dr.Read
                Dim _ITEM As New BE_DISTRIBUIDOR
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.TX_DISTRIBUIDOR = Dame_Texto(dr("TX_DISTRIBUIDOR"))
                _ITEM.ID_PAIS = Dame_Entero(dr("ID_PAIS"))
                _ITEM.TX_DIRECCION = Dame_Texto(dr("TX_DIRECCION"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.TX_CIUDAD = Dame_Texto(dr("TX_CIUDAD"))
                _ITEM.TX_COMENTARIO = Dame_Texto(dr("TX_COMENTARIO"))
                _ITEM.TX_PAIS = Dame_Texto(dr("TX_PAIS"))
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
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_DISTRIBUIDOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As BE_DISTRIBUIDOR
        Dim _ITEM As New BE_DISTRIBUIDOR
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.id(cn, BE_DISTRIBUIDOR)
            If dr.Read Then
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.TX_DISTRIBUIDOR = Dame_Texto(dr("TX_DISTRIBUIDOR"))
                _ITEM.TX_DIRECCION = Dame_Texto(dr("TX_DIRECCION"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.ID_PAIS = Dame_Entero(dr("ID_PAIS"))
                _ITEM.TX_CIUDAD = Dame_Texto(dr("TX_CIUDAD"))
                _ITEM.TX_COMENTARIO = Dame_Texto(dr("TX_COMENTARIO"))
                _ITEM.TX_PAIS = Dame_Texto(dr("TX_PAIS"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst_activos(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As List(Of BE_DISTRIBUIDOR)
        Dim _RESULTADO As New List(Of BE_DISTRIBUIDOR)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst_activos(cn, BE_DISTRIBUIDOR)
            While dr.Read
                Dim _ITEM As New BE_DISTRIBUIDOR
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.TX_DISTRIBUIDOR = Dame_Texto(dr("TX_DISTRIBUIDOR"))
                _ITEM.TX_PAIS = Dame_Texto(dr("TX_PAIS"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_DISTRIBUIDOR
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class