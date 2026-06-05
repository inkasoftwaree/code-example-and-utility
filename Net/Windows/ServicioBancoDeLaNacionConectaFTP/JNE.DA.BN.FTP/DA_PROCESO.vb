Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.BN.FTP, JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.DA
''' Class	 : DA_PROCESO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_PROCESO
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal PROCESO As BE_PROCESO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(8) {}
        Try
            arrParam(0) = New OracleParameter("ID_PROCESO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = PROCESO.ID_PROCESO
            arrParam(1) = New OracleParameter("TX_FECHA_PROCESO", OracleDbType.Varchar2, 8, ParameterDirection.Input)
            arrParam(1).Value = PROCESO.TX_FECHA_PROCESO
            arrParam(2) = New OracleParameter("TX_HORA_PROCESO", OracleDbType.Varchar2, 6, ParameterDirection.Input)
            arrParam(2).Value = PROCESO.TX_HORA_PROCESO
            arrParam(3) = New OracleParameter("TX_FECHA_ARCHIVO", OracleDbType.Varchar2, 8, ParameterDirection.Input)
            arrParam(3).Value = PROCESO.TX_FECHA_ARCHIVO
            arrParam(4) = New OracleParameter("QT_REGISTRO_CAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(4).Value = PROCESO.QT_REGISTRO_CAL
            arrParam(5) = New OracleParameter("TX_NOMBRE_ARCHIVO", OracleDbType.Varchar2, 64, ParameterDirection.Input)
            arrParam(5).Value = PROCESO.TX_NOMBRE_ARCHIVO
            arrParam(6) = New OracleParameter("NO_USU_CRE", OracleDbType.Varchar2, 60, ParameterDirection.Input)
            arrParam(6).Value = PROCESO.ID_USU_CRE
            arrParam(7) = New OracleParameter("QT_REGISTRO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(7).Value = PROCESO.QT_REGISTRO
            arrParam(8) = New OracleParameter("SS_TOTAL", OracleDbType.Double, ParameterDirection.Input)
            arrParam(8).Value = PROCESO.SS_TOTAL
            OracleHelper.EjecutarQR("PROCESO_add", arrParam)
            Return Dame_Entero(arrParam(0).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a Datos para Editar el Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal PROCESO As BE_PROCESO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(9) {}
        Try
            arrParam(0) = New OracleParameter("ID_PROCESO", OracleDbType.Int32, ParameterDirection.InputOutput)
            arrParam(0).Value = PROCESO.ID_PROCESO
            arrParam(1) = New OracleParameter("TX_FECHA_PROCESO", OracleDbType.Varchar2, 8, ParameterDirection.Input)
            arrParam(1).Value = PROCESO.TX_FECHA_PROCESO
            arrParam(2) = New OracleParameter("TX_HORA_PROCESO", OracleDbType.Varchar2, 6, ParameterDirection.Input)
            arrParam(2).Value = PROCESO.TX_HORA_PROCESO
            arrParam(3) = New OracleParameter("TX_FECHA_ARCHIVO", OracleDbType.Varchar2, 8, ParameterDirection.Input)
            arrParam(3).Value = PROCESO.TX_FECHA_ARCHIVO
            arrParam(4) = New OracleParameter("QT_REGISTRO_CAL", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(4).Value = PROCESO.QT_REGISTRO_CAL
            arrParam(5) = New OracleParameter("TX_NOMBRE_ARCHIVO", OracleDbType.Varchar2, 64, ParameterDirection.Input)
            arrParam(5).Value = PROCESO.TX_NOMBRE_ARCHIVO
            arrParam(6) = New OracleParameter("NO_USU_MOD", OracleDbType.Varchar2, 60, ParameterDirection.Input)
            arrParam(6).Value = PROCESO.ID_USU_MOD
            arrParam(7) = New OracleParameter("QT_REGISTRO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(7).Value = PROCESO.QT_REGISTRO
            arrParam(8) = New OracleParameter("SS_TOTAL", OracleDbType.Double, ParameterDirection.Input)
            arrParam(8).Value = PROCESO.SS_TOTAL
            arrParam(9) = New OracleParameter("SS_TOTAL_CAL", OracleDbType.Double, ParameterDirection.Input)
            arrParam(9).Value = PROCESO.SS_TOTAL_CAL
            OracleHelper.EjecutarQR("PROCESO_edit", arrParam)
            Return Dame_Entero(arrParam(0).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal PROCESO As BE_PROCESO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
        Try
            arrParam(0) = New OracleParameter("ID_PROCESO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = PROCESO.ID_PROCESO
            arrParam(1) = New OracleParameter("ID_EST_REG", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(1).Value = PROCESO.ID_EST_REG
            arrParam(2) = New OracleParameter("NO_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(2).Value = PROCESO.ID_USU_MOD
            OracleHelper.EjecutarQR("PROCESO_edit_est", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal PROCESO As BE_PROCESO) As Integer
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("ID_PROCESO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = PROCESO.ID_PROCESO
            arrParam(1) = New OracleParameter("NO_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
            arrParam(1).Value = PROCESO.ID_USU_MOD
            OracleHelper.EjecutarQR("PROCESO_del", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="CN"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal CN As OracleConnection) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
        Try
            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(CN, "pkg_PROCESO.lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="PROCESO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As OracleConnection, ByVal PROCESO As BE_PROCESO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("ID_PROCESO", OracleDbType.Int32, ParameterDirection.Input)
            arrParam(0).Value = PROCESO.ID_PROCESO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "pkg_PROCESO.ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="PROCESO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_FECHA(ByVal cn As OracleConnection, ByVal PROCESO As BE_PROCESO) As OracleDataReader
        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
        Try
            arrParam(0) = New OracleParameter("TX_FECHA_PROCESO", OracleDbType.Char, 8, ParameterDirection.Input)
            arrParam(0).Value = PROCESO.TX_FECHA_PROCESO
            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
            Return OracleHelper.ObtenerDR(cn, "pkg_PROCESO.lst_x_fecha", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class