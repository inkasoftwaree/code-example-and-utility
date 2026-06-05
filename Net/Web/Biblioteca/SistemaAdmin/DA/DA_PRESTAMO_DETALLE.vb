Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_PRESTAMO_DETALLE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_PRESTAMO_DETALLE
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="tr"></param>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal tr As SqlTransaction, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(6) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_TIPO_MATERIAL
            arrParam(3) = New SqlParameter("FE_DEVOLUCION", SqlDbType.Char, 14)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(4) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(4).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(5) = New SqlParameter("ID_ADQUISICION_PRESTADO", SqlDbType.Int)
            arrParam(5).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO
            arrParam(6) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(6).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQRTx(tr, "PRESTAMO_DETALLE_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="tr"></param>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal tr As SqlTransaction, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("FE_DEVOLUCION", SqlDbType.Char, 14)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(3) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(4) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQRTx(tr, "PRESTAMO_DETALLE_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("PRESTAMO_DETALLE_DEL", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ANULAR(ByVal cn As SqlConnection, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("PRESTAMO_DETALLE_ANULAR", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_PRESTAMO(ByVal CN As SqlConnection, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            Return DataHelper.ObtenerDR(CN, "PKG_PRESTAMO_DETALLE_LST_X_PRESTAMO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal CN As SqlConnection, ByVal BE_PRESTAMO As BE_PRESTAMO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(5) {}
        Try
            arrParam(0) = New SqlParameter("@ID_TIPO_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(1) = New SqlParameter("@FE_PRESTAMO_INI", SqlDbType.Char, 8)
            arrParam(1).Value = BE_PRESTAMO.FE_INICIAL
            arrParam(2) = New SqlParameter("@FE_PRESTAMO_FIN", SqlDbType.Char, 8)
            arrParam(2).Value = BE_PRESTAMO.FE_FINAL
            arrParam(3) = New SqlParameter("ID_CLIENTE", SqlDbType.Int)
            arrParam(3).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(4) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(4).Value = BE_PRESTAMO.ID_MATERIAL
            Return DataHelper.ObtenerDR(CN, "PKG_PRESTAMO_DETALLE_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            Return DataHelper.ObtenerDR(cn, "PKG_PRESTAMO_DETALLE_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEVOLVER(ByVal BE_PRESTAMO_DETALLE As BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(6) {}
        Try
            arrParam(0) = New SqlParameter("ID_PRESTAMO", SqlDbType.Int)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New SqlParameter("FE_DEVOLUCION_EFECTIVA", SqlDbType.Char, 14)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION_EFECTIVA
            arrParam(4) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            arrParam(5) = New SqlParameter("FE_DEVOLUCION", SqlDbType.Char, 14)
            arrParam(5).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(6) = New SqlParameter("FL_RENOVACION", SqlDbType.Int)
            arrParam(6).Value = BE_PRESTAMO_DETALLE.FL_RENOVACION
            DataHelper.EjecutarQR("PRESTAMO_DETALLE_DEVOLVER", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

 
End Class