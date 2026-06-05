Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_CARATULA
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_CARATULA
    Inherits BL_BASE

    Private data As New DA_CARATULA
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_CARATULA"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_CARATULA As BE_CARATULA) As Integer
        Try
            Return data.ADD(Nothing, BE_CARATULA)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_CARATULA"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_CARATULA As BE_CARATULA) As Integer
        Try
            Return data.DEL(Nothing, BE_CARATULA)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID_BL(ByVal BE_CARATULA As BE_CARATULA) As BE_CARATULA
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Dim _ITEM As New BE_CARATULA
        Try
            dr = data.ID(cn, BE_CARATULA)
            If dr.Read Then
                _ITEM.BL_ARCHIVO = CType(dr("BL_ARCHIVO"), Byte())
                _ITEM.TX_FORMATO = Dame_Texto(dr("TX_FORMATO"))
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
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_CARATULA As BE_CARATULA) As BE_CARATULA
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Dim _ITEM As New BE_CARATULA
        Try
            BE_CARATULA.ID_EST_REG = 1
            dr = data.ID(cn, BE_CARATULA)
            If dr.Read Then
                _ITEM.FL_EXISTE = True
                _ITEM.ID_CARATULA = Dame_Entero(dr("ID_CARATULA"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_ARCHIVO = Dame_Entero(dr("ID_TIPO_ARCHIVO"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.TX_FORMATO = Dame_Texto(dr("TX_FORMATO"))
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
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	01/03/2012	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_MATERIAL(ByVal BE_CARATULA As BE_CARATULA) As List(Of BE_CARATULA)
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Dim _RESULTADO As New List(Of BE_CARATULA)
        Try
            BE_CARATULA.ID_EST_REG = 1
            dr = data.LST_X_MATERIAL(cn, BE_CARATULA)
            While dr.Read
                Dim _ITEM As New BE_CARATULA
                _ITEM.ID_CARATULA = Dame_Entero(dr("ID_CARATULA"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_ARCHIVO = Dame_Entero(dr("ID_TIPO_ARCHIVO"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.TX_TIPO_ARCHIVO = Dame_Texto(dr("TX_TIPO_ARCHIVO"))
                _ITEM.TX_FORMATO = Dame_Texto(dr("TX_FORMATO"))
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
        data = New DA_CARATULA
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class