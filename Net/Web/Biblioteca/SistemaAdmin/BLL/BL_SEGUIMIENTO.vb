Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_SEGUIMIENTO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_SEGUIMIENTO
    Inherits BL_BASE
    Private data As New DA_SEGUIMIENTO
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Try
            Return data.ADD(Nothing, BE_SEGUIMIENTO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Try
            Return data.EDIT(Nothing, BE_SEGUIMIENTO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Try
            Return data.EDIT_EST(BE_SEGUIMIENTO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As Integer
        Try
            Return data.DEL(Nothing, BE_SEGUIMIENTO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As List(Of BE_SEGUIMIENTO)
        Dim _RESULTADO As New List(Of BE_SEGUIMIENTO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(CN, BE_SEGUIMIENTO)
            While dr.Read
                Dim _ITEM As New BE_SEGUIMIENTO
                _ITEM.FE_DOCUMENTO = Dame_Texto(dr("FE_DOCUMENTO"))
                _ITEM.FE_FACTURA = Dame_Texto(dr("FE_FACTURA"))
                _ITEM.NU_ORDEN_COMPRA = Dame_Entero(dr("NU_ORDEN_COMPRA"))
                _ITEM.NU_MONTO = Dame_Entero(dr("NU_MONTO"))
                _ITEM.FE_ORDEN_COMPRA = Dame_Texto(dr("FE_ORDEN_COMPRA"))
                _ITEM.ID_EDITORIAL = Dame_Entero(dr("ID_EDITORIAL"))
                _ITEM.TX_DOCUMENTO = Dame_Texto(dr("TX_DOCUMENTO"))
                _ITEM.TX_FACTURA = Dame_Texto(dr("TX_FACTURA"))
                _ITEM.TX_OBSERVACION = Dame_Texto(dr("TX_OBSERVACION"))
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.QT_SEGUIMIENTO_DETALLE = Dame_Entero(dr("QT_SEGUIMIENTO_DETALLE"))
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.FL_CAJA_CHICA = Dame_Texto(dr("FL_CAJA_CHICA"))
                _ITEM.ID_TIPO_DOCUMENTO = Dame_Entero(dr("ID_TIPO_DOCUMENTO"))
                _ITEM.TX_TIPO_DOCUMENTO = Dame_Texto(dr("TX_TIPO_DOCUMENTO"))
                _ITEM.ID_FORMA_ADQUISICION = Dame_Entero(dr("ID_FORMA_ADQUISICION"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_SEGUIMIENTO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As BE_SEGUIMIENTO
        Dim _ITEM As New BE_SEGUIMIENTO
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.id(cn, BE_SEGUIMIENTO)
            If dr.Read Then
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.NU_ORDEN_COMPRA = Dame_Entero(dr("NU_ORDEN_COMPRA"))
                _ITEM.NU_MONTO = Dame_Double(dr("NU_MONTO"))
                _ITEM.FE_ORDEN_COMPRA = Dame_Texto(dr("FE_ORDEN_COMPRA"))
                _ITEM.TX_DOCUMENTO = Dame_Texto(dr("TX_DOCUMENTO"))
                _ITEM.FE_DOCUMENTO = Dame_Texto(dr("FE_DOCUMENTO"))
                _ITEM.ID_EDITORIAL = Dame_Entero(dr("ID_EDITORIAL"))
                _ITEM.TX_OBSERVACION = Dame_Texto(dr("TX_OBSERVACION"))
                _ITEM.ID_DISTRIBUIDOR = Dame_Entero(dr("ID_DISTRIBUIDOR"))
                _ITEM.TX_FACTURA = Dame_Texto(dr("TX_FACTURA"))
                _ITEM.FE_FACTURA = Dame_Texto(dr("FE_FACTURA"))
                _ITEM.TX_DISTRIBUIDOR = Dame_Texto(dr("TX_DISTRIBUIDOR"))
                _ITEM.TX_EDITORIAL = Dame_Texto(dr("TX_EDITORIAL"))
                _ITEM.FL_CAJA_CHICA = Dame_Texto(dr("FL_CAJA_CHICA"))
                _ITEM.ID_TIPO_DOCUMENTO = Dame_Entero(dr("ID_TIPO_DOCUMENTO"))
                _ITEM.TX_TIPO_DOCUMENTO = Dame_Texto(dr("TX_TIPO_DOCUMENTO"))
                _ITEM.ID_FORMA_ADQUISICION = Dame_Entero(dr("ID_FORMA_ADQUISICION"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function
    Public Function LST_X_MATERIAL(ByVal BE_SEGUIMIENTO As BE_SEGUIMIENTO) As List(Of BE_SEGUIMIENTO)
        Dim _RESULTADO As New List(Of BE_SEGUIMIENTO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_X_MATERIAL(CN, BE_SEGUIMIENTO)
            While dr.Read
                Dim _ITEM As New BE_SEGUIMIENTO
                _ITEM.FE_DOCUMENTO = Dame_Texto(dr("FE_DOCUMENTO"))
                _ITEM.FE_FACTURA = Dame_Texto(dr("FE_FACTURA"))
                _ITEM.NU_ORDEN_COMPRA = Dame_Entero(dr("NU_ORDEN_COMPRA"))
                _ITEM.NU_MONTO = Dame_Entero(dr("NU_MONTO"))
                _ITEM.FE_ORDEN_COMPRA = Dame_Texto(dr("FE_ORDEN_COMPRA"))
                _ITEM.TX_DOCUMENTO = Dame_Texto(dr("TX_DOCUMENTO"))
                _ITEM.TX_FACTURA = Dame_Texto(dr("TX_FACTURA"))
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.ID_SEGUIMIENTO_DETALLE = Dame_Entero(dr("ID_SEGUMIENTO_DETALLE"))
                _ITEM.FL_CAJA_CHICA = Dame_Texto(dr("FL_CAJA_CHICA"))
                _ITEM.TX_TIPO_DOCUMENTO = Dame_Texto(dr("TX_TIPO_DOCUMENTO"))
                _ITEM.ID_FORMA_ADQUISICION = Dame_Entero(dr("ID_FORMA_ADQUISICION"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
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
        data = New DA_SEGUIMIENTO
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class