Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL_CEDIE
''' Class	 : BL_PRESTAMO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_PRESTAMO
    Inherits BL_BASE
    Private data As New DA_PRESTAMO
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_PRESTAMO As BE_PRESTAMO) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_PRESTAMO As New DA_PRESTAMO
        Dim DA_PRESTAMO_DETALLE As New DA_PRESTAMO_DETALLE
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            BE_PRESTAMO.ID_PRESTAMO = DA_PRESTAMO.ADD(TRANSACCION, BE_PRESTAMO)
            For Each _ITEM As BE_PRESTAMO_DETALLE In BE_PRESTAMO.COL_PRESTAMO_DETALLE
                _ITEM.ID_PRESTAMO = BE_PRESTAMO.ID_PRESTAMO
                DA_PRESTAMO_DETALLE.ADD(TRANSACCION, _ITEM)
            Next
            TRANSACCION.Commit()
            Return BE_PRESTAMO.ID_PRESTAMO
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_PRESTAMO.Dispose()
            DA_PRESTAMO = Nothing
            DA_PRESTAMO_DETALLE.Dispose()
            DA_PRESTAMO_DETALLE = Nothing
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_PRESTAMO As BE_PRESTAMO) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_PRESTAMO As New DA_PRESTAMO
        Dim DA_PRESTAMO_DETALLE As New DA_PRESTAMO_DETALLE
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            DA_PRESTAMO.EDIT(TRANSACCION, BE_PRESTAMO)
            For Each _ITEM As BE_PRESTAMO_DETALLE In BE_PRESTAMO.COL_PRESTAMO_DETALLE
                DA_PRESTAMO_DETALLE.EDIT(TRANSACCION, _ITEM)
            Next
            TRANSACCION.Commit()
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            DA_PRESTAMO.Dispose()
            DA_PRESTAMO = Nothing
            DA_PRESTAMO_DETALLE.Dispose()
            DA_PRESTAMO_DETALLE = Nothing
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_PRESTAMO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_PRESTAMO As BE_PRESTAMO) As BE_PRESTAMO
        Dim _ITEM As New BE_PRESTAMO
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, BE_PRESTAMO)
            If dr.Read Then
                _ITEM.ID_PRESTAMO = Dame_Entero(dr("ID_PRESTAMO"))
                _ITEM.ID_TIPO_PRESTAMO = Dame_Entero(dr("ID_TIPO_PRESTAMO"))
                _ITEM.FE_PRESTAMO = Dame_Texto(dr("FE_PRESTAMO"))
                _ITEM.FE_RESERVA = Dame_Texto(dr("FE_RESERVA"))
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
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
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal BE_PRESTAMO As BE_PRESTAMO) As List(Of BE_PRESTAMO)
        Dim _RESULTADO As New List(Of BE_PRESTAMO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(CN, BE_PRESTAMO)
            While dr.Read
                Dim _ITEM As New BE_PRESTAMO
                _ITEM.ID_PRESTAMO = Dame_Entero(dr("ID_PRESTAMO"))
                _ITEM.FE_PRESTAMO = Dame_Texto(dr("FE_PRESTAMO"))
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.FE_RESERVA = Dame_Texto(dr("FE_RESERVA"))
                _ITEM.ID_TIPO_PRESTAMO = Dame_Entero(dr("ID_TIPO_PRESTAMO"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.QT_PRESTAMOS_ACTIVOS = Dame_Entero(dr("QT_PRESTAMOS_ACTIVOS"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_PRESTAMO
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class