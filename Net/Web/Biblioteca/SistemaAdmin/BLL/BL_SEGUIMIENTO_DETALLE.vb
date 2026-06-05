Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_SEGUIMIENTO_DETALLE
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
Public Class BL_SEGUIMIENTO_DETALLE
    Inherits BL_BASE
    Private data As New DA_SEGUIMIENTO_DETALLE
    Public Function ADD(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Try
            Return data.ADD(Nothing, BE_SEGUIMIENTO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Agregar_Pre_Ingreso(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As BE_SEGUIMIENTO_DETALLE
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_MATERIAL As New DA_MATERIAL
        Dim DA_MATERIAL_AUTOR As New DA_MATERIAL_AUTOR
        Dim DA_PARAMETRO As New DA_PARAMETRO
        Try
            BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL = DA_PARAMETRO.ID_MATERIAL()
            BE_SEGUIMIENTO_DETALLE.ID_MATERIAL = BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            DA_MATERIAL.Agregar_Pre_Ingreso(CONEXION, BE_SEGUIMIENTO_DETALLE.MATERIAL)
            BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = data.ADD(CONEXION, BE_SEGUIMIENTO_DETALLE)
            For I As Integer = 0 To BE_SEGUIMIENTO_DETALLE.MATERIAL.MATERIAL_AUTOR.Count - 1
                Dim MATERIAL_AUTOR As BE_MATERIAL_AUTOR = BE_SEGUIMIENTO_DETALLE.MATERIAL.MATERIAL_AUTOR.Item(I)
                MATERIAL_AUTOR.ID_MATERIAL = BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL
                DA_MATERIAL_AUTOR.ADD(CONEXION, MATERIAL_AUTOR)
                MATERIAL_AUTOR = Nothing
            Next I
            TRANSACCION.Commit()
            Return BE_SEGUIMIENTO_DETALLE
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_MATERIAL.Dispose()
            DA_MATERIAL = Nothing
            DA_PARAMETRO.Dispose()
            DA_PARAMETRO = Nothing
            DA_MATERIAL_AUTOR.Dispose()
            DA_MATERIAL_AUTOR = Nothing
        End Try
    End Function


    Public Function Editar_Pre_Ingreso(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As BE_SEGUIMIENTO_DETALLE
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_MATERIAL As New DA_MATERIAL
        Dim DA_MATERIAL_AUTOR As New DA_MATERIAL_AUTOR
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            DA_MATERIAL.Editar_Pre_Ingreso(CONEXION, BE_SEGUIMIENTO_DETALLE.MATERIAL)
            data.EDIT(CONEXION, BE_SEGUIMIENTO_DETALLE)
            DA_MATERIAL_AUTOR.DEL(CONEXION, BE_SEGUIMIENTO_DETALLE.MATERIAL)
            For I As Integer = 0 To BE_SEGUIMIENTO_DETALLE.MATERIAL.MATERIAL_AUTOR.Count - 1
                Dim MATERIAL_AUTOR As BE_MATERIAL_AUTOR = BE_SEGUIMIENTO_DETALLE.MATERIAL.MATERIAL_AUTOR.Item(I)
                MATERIAL_AUTOR.ID_MATERIAL = BE_SEGUIMIENTO_DETALLE.MATERIAL.ID_MATERIAL
                DA_MATERIAL_AUTOR.ADD(CONEXION, MATERIAL_AUTOR)
                MATERIAL_AUTOR = Nothing
            Next I
            TRANSACCION.Commit()
            Return BE_SEGUIMIENTO_DETALLE
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_MATERIAL.Dispose()
            DA_MATERIAL = Nothing
            DA_MATERIAL_AUTOR.Dispose()
            DA_MATERIAL_AUTOR = Nothing
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Try
            Return data.DEL(Nothing, BE_SEGUIMIENTO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As List(Of BE_SEGUIMIENTO_DETALLE)
        Dim _RESULTADO As New List(Of BE_SEGUIMIENTO_DETALLE)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.lst(CN, BE_SEGUIMIENTO_DETALLE)
            While dr.Read
                Dim _ITEM As New BE_SEGUIMIENTO_DETALLE
                _ITEM.ID_SEGUIMIENTO_DETALLE = Dame_Entero(dr("ID_SEGUMIENTO_DETALLE"))
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.NU_CANTIDAD_ORDENADA = Dame_Entero(dr("NU_CANTIDAD_ORDENADA"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))
                _ITEM.TX_PERIODICIDAD = Dame_Texto(dr("TX_PERIODICIDAD"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.QT_ADQUISICIONES_RECIBIDAS = Dame_Entero(dr("QT_ADQUISICIONES_RECIBIDAS"))
                _ITEM.FL_PREINGRESO = Dame_Texto(dr("FL_PREINGRESO"))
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
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As BE_SEGUIMIENTO_DETALLE
        Dim _ITEM As New BE_SEGUIMIENTO_DETALLE
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, BE_SEGUIMIENTO_DETALLE)
            If dr.Read Then
                _ITEM.ID_SEGUIMIENTO_DETALLE = Dame_Entero(dr("ID_SEGUMIENTO_DETALLE"))
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIP_MAT"))
                _ITEM.NU_CANTIDAD_ORDENADA = Dame_Entero(dr("NU_CANTIDAD_ORDENADA"))
                _ITEM.MATERIAL.TX_TITULO_MATERIAL = Dame_Texto(dr("tx_titulo"))
                _ITEM.MATERIAL.ID_TIPO_MATERIAL = Dame_Entero(dr("id_tip_mat"))
                _ITEM.QT_ADQUISICIONES_RECIBIDAS = Dame_Entero(dr("QT_ADQUISICIONES_RECIBIDAS"))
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
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function SEGUIMIENTO_DETALLE_DEL_X_SEGUIMIENTO(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Try
            Return data.SEGUIMIENTO_DETALLE_DEL_X_SEGUIMIENTO(BE_SEGUIMIENTO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_MATERIAL(ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As List(Of BE_SEGUIMIENTO_DETALLE)
        Dim _RESULTADO As New List(Of BE_SEGUIMIENTO_DETALLE)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_X_MATERIAL(CN, BE_SEGUIMIENTO_DETALLE)
            While dr.Read
                Dim _ITEM As New BE_SEGUIMIENTO_DETALLE
                _ITEM.ID_SEGUIMIENTO_DETALLE = Dame_Entero(dr("ID_SEGUMIENTO_DETALLE"))
                _ITEM.ID_SEGUIMIENTO = Dame_Entero(dr("ID_SEGUIMIENTO"))
                _ITEM.TX_FORMA_ADQUISICION = Dame_Texto(dr("TX_FORMA_ADQUISICION"))
                _ITEM.ID_FORMA_ADQUISICION = Dame_Entero(dr("ID_FORMA_ADQUISICION"))
                _ITEM.TX_DOCUMENTO = Dame_Texto(dr("TX_DOCUMENTO"))
                _ITEM.TX_TIPO_DOCUMENTO = Dame_Texto(dr("TX_TIPO_DOCUMENTO"))
                _ITEM.FE_DOCUMENTO = Dame_Texto(dr("FE_DOCUMENTO"))
                _ITEM.TX_FACTURA = Dame_Texto(dr("TX_FACTURA"))
                _ITEM.FE_FACTURA = Dame_Texto(dr("FE_FACTURA"))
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
        data = New DA_SEGUIMIENTO_DETALLE
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class