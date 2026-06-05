Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_SEGUIMIENTO_DETALLE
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
Public Class DA_SEGUIMIENTO_DETALLE
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUMIENTO_DETALLE", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            arrParam(1) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO
            arrParam(2) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(2).Value = BE_SEGUIMIENTO_DETALLE.ID_MATERIAL
            arrParam(3) = New SqlParameter("NU_CANTIDAD_ORDENADA", SqlDbType.Int)
            arrParam(3).Value = BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA
            arrParam(4) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            If Not cn Is Nothing Then
                DataHelper.EjecutarQRTx(cn, "SEGUIMIENTO_DETALLE_ADD", arrParam)
            Else
                DataHelper.EjecutarQR("SEGUIMIENTO_DETALLE_ADD", arrParam)
            End If
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Editar un Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("ID_SEGUMIENTO_DETALLE", SqlDbType.Int)
            arrParam(1).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            arrParam(2) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(2).Value = BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA
            arrParam(3) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            If Not cn Is Nothing Then
                DataHelper.EjecutarQRTx(cn, "SEGUIMIENTO_DETALLE_EDIT", arrParam)
            Else
                DataHelper.EjecutarQR("SEGUIMIENTO_DETALLE_EDIT", arrParam)
            End If
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUMIENTO_DETALLE", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("SEGUIMIENTO_DETALLE_del", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO
            Return DataHelper.ObtenerDR(cn, "pkg_SEGUIMIENTO_DETALLE.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUMIENTO_DETALLE", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE
            Return DataHelper.ObtenerDR(cn, "pkg_SEGUIMIENTO_DETALLE.ID", arrParam)
        Catch ex As Exception
            Throw ex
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
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_SEGUIMIENTO", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("SEGUIMIENTO_DETALLE_DEL_ALL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_SEGUIMIENTO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_MATERIAL(ByVal cn As SqlConnection, ByVal BE_SEGUIMIENTO_DETALLE As BE_SEGUIMIENTO_DETALLE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_SEGUIMIENTO_DETALLE.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "pkg_SEGUIMIENTO_DETALLE.LST_X_MATERIAL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class