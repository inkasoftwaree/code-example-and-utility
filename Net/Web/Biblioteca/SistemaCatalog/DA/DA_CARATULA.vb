Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports BE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_CARATULA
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
Public Class DA_CARATULA
    Inherits DA_BASE

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As OracleConnection, ByVal BE_CARATULA As BE_CARATULA) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("ID_EST_REG", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = BE_CARATULA.ID_EST_REG
            arrParam(1) = New OracleParameter("ID_MATERIAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = BE_CARATULA.ID_MATERIAL
            arrParam(2) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "pkg_CARATULA.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class