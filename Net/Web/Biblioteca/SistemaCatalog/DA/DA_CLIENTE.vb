Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_CLIENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_CLIENTE
    Inherits DA_BASE

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_CLIENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	10/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_USUARIO(ByVal cn As OracleConnection, ByVal BE_CLIENTE As BE.BE_CLIENTE) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_USUARIO", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(0).Value = BE_CLIENTE.TX_USUARIO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "PKG_EXT_CLIENTE.LST_X_USUARIO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class