Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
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
    ''' <param name="cn"></param>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function PRESTAMO_DETALLE_ADD(ByVal cn As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New OracleParameter("ID_TIPO_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_TIPO_MATERIAL
            arrParam(3) = New OracleParameter("FE_DEVOLUCION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(4) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(5) = New OracleParameter("ID_ADQUISICION_PRESTADO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(5).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO
            arrParam(6) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(6).Value = BE_PRESTAMO_DETALLE.TX_USU_CRE
            OracleHelper.EjecutarQRTx(cn, "PRESTAMO_DETALLE_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function PRESTAMO_DETALLE_EDIT(ByVal cn As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(4) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New OracleParameter("FE_DEVOLUCION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(3) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(4) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO_DETALLE.TX_USU_CRE
            OracleHelper.EjecutarQRTx(cn, "PRESTAMO_DETALLE_EDIT", arrParam)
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
    Public Function ELIMINAR(ByVal cn As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(3) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New OracleParameter("TX_USU_ELI", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.TX_USU_ELI
            OracleHelper.EjecutarQR("PRESTAMO_DETALLE_DEL", arrParam)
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
    Public Function ANULAR(ByVal cn As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(3) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New OracleParameter("TX_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.TX_USU_MOD
            OracleHelper.EjecutarQR("PRESTAMO_DETALLE_ANULAR", arrParam)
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
    Public Function LST_X_PRESTAMO(ByVal CN As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            arrParam(1) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            Return OracleHelper.ObtenerDR(CN, "PKG_PRESTAMO_DETALLE.LST_X_PRESTAMO", arrParam)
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
    Public Function LST(ByVal CN As OracleConnection, ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(5) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            arrParam(1) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(2) = New OracleParameter("FE_INICIAL", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO.FE_INICIAL
            arrParam(3) = New OracleParameter("FE_FINAL", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO.FE_FINAL
            arrParam(4) = New OracleParameter("ID_CLIENTE", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(5) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(5).Value = BE_PRESTAMO.ID_MATERIAL
            Return OracleHelper.ObtenerDR(CN, "PKG_PRESTAMO_DETALLE.LST", arrParam)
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
    Public Function ID(ByVal cn As OracleConnection, ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(3) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            arrParam(1) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(2) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(3) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            Return OracleHelper.ObtenerDR(cn, "PKG_PRESTAMO_DETALLE.ID", arrParam)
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
    Public Function DEVOLVER(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = BE_PRESTAMO_DETALLE.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO_DETALLE.ID_MATERIAL
            arrParam(2) = New OracleParameter("ID_ADQUISICION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO_DETALLE.ID_ADQUISICION
            arrParam(3) = New OracleParameter("FE_DEVOLUCION_EFECTIVA", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION_EFECTIVA
            arrParam(4) = New OracleParameter("TX_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO_DETALLE.TX_USU_MOD
            arrParam(5) = New OracleParameter("FE_DEVOLUCION", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(5).Value = BE_PRESTAMO_DETALLE.FE_DEVOLUCION
            arrParam(6) = New OracleParameter("FL_RENOVACION", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(6).Value = BE_PRESTAMO_DETALLE.FL_RENOVACION
            OracleHelper.EjecutarQR("PRESTAMO_DETALLE_DEVOLVER", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


End Class