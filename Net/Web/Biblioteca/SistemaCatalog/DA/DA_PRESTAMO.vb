Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types

''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_PRESTAMO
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
Public Class DA_PRESTAMO
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Agregar(ByVal cn As OracleConnection, ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(5) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_CLIENTE", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(2) = New OracleParameter("ID_TIPO_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(3) = New OracleParameter("FE_PRESTAMO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO.FE_PRESTAMO
            arrParam(4) = New OracleParameter("FE_RESERVA", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO.FE_RESERVA
            arrParam(5) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(5).Value = BE_PRESTAMO.TX_USU_CRE
            OracleHelper.EjecutarQRTx(cn, "PRESTAMO_ADD", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Editar(ByVal cn As OracleConnection, ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(4) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            arrParam(1) = New OracleParameter("ID_CLIENTE", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(2) = New OracleParameter("ID_TIPO_PRESTAMO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(3) = New OracleParameter("FE_PRESTAMO", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO.FE_PRESTAMO
            arrParam(4) = New OracleParameter("TX_USU_CRE", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO.TX_USU_CRE
            OracleHelper.EjecutarQR("PRESTAMO_EDIT", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_PRESTAMO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As OracleConnection, ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("ID_PRESTAMO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = BE_PRESTAMO.ID_PRESTAMO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "pkg_PRESTAMO.id", arrParam)
        Catch ex As Exception
            Throw ex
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
    Public Function LST(ByVal cn As OracleConnection, ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(5) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            arrParam(1) = New OracleParameter("ID_TIPO_BUSQUEDA", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_PRESTAMO.ID_TIPO_PRESTAMO
            arrParam(2) = New OracleParameter("FE_INICIAL", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(2).Value = BE_PRESTAMO.FE_INICIAL
            arrParam(3) = New OracleParameter("FE_RESERVA", OracleDbType.Char, 14, ParameterDirection.Input)
            arrParam(3).Value = BE_PRESTAMO.FE_FINAL
            arrParam(4) = New OracleParameter("ID_CLIENTE", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(4).Value = BE_PRESTAMO.ID_CLIENTE
            arrParam(5) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(5).Value = BE_PRESTAMO.ID_MATERIAL
            Return OracleHelper.ObtenerDR(cn, "PKG_PRESTAMO.LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
 
End Class