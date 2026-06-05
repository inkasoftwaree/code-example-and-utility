'Option Strict On
'Option Explicit On
'Imports Oracle.DataAccess.Client
'Imports Oracle.DataAccess.Types
'''' -----------------------------------------------------------------------------
'''' Project	 : JNE.BN.FTP.DA
'''' Class	 : DA_CONFIGUACION
' '''
'''' -----------------------------------------------------------------------------
'''' <summary>
' '''
'''' </summary>
'''' <remarks>
'''' </remarks>
'''' <history>
'''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'''' </history>
'''' -----------------------------------------------------------------------------
'Public Class DA_CONFIGURACION
'    Inherits DA_BASE
'    Implements IInterfaz

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
'    ''' </summary>
'    ''' <param name="cn"></param>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Agregar(ByVal cn As Object, ByVal param As Object) As Object Implements IInterfaz.Agregar
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
'        Try
'            arrParam(0) = New OracleParameter("NO_CONFIGURACION", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
'            arrParam(0).Value = CONFIGUACION.NO_CONFIGURACION
'            arrParam(1) = New OracleParameter("NO_HOST", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(1).Value = CONFIGUACION.NO_HOST
'            arrParam(2) = New OracleParameter("NO_PUERTO", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
'            arrParam(2).Value = CONFIGUACION.NO_PUERTO
'            arrParam(3) = New OracleParameter("NO_USUARIO", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(3).Value = CONFIGUACION.NO_USUARIO
'            arrParam(4) = New OracleParameter("NO_CLAVE", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(4).Value = CONFIGUACION.NO_CLAVE
'            arrParam(5) = New OracleParameter("CO_CONFIGURACION", OracleDbType.Int32, ParameterDirection.InputOutput)
'            arrParam(5).Value = CONFIGUACION.CO_CONFIGURACION

'            arrParam(6) = New OracleParameter("NO_USU_CRE", OracleDbType.Int32, ParameterDirection.Input)
'            arrParam(6).Value = CONFIGUACION.NO_USU_CRE
'            OracleHelper.EjecutarQR("CONFIGUACION_add", arrParam)
'            Return arrParam(0).Value
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    '''   Procedimiento de Acceso a Datos para Editar el Registro
'    ''' </summary>
'    ''' <param name="cn"></param>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Editar(ByVal cn As Object, ByVal param As Object) As Object Implements IInterfaz.Editar
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(6) {}
'        Try
'            arrParam(0) = New OracleParameter("NO_CONFIGURACION", OracleDbType.NVarchar2, 100, ParameterDirection.Input)
'            arrParam(0).Value = CONFIGUACION.NO_CONFIGURACION
'            arrParam(1) = New OracleParameter("NO_HOST", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(1).Value = CONFIGUACION.NO_HOST
'            arrParam(2) = New OracleParameter("NO_PUERTO", OracleDbType.NVarchar2, 20, ParameterDirection.Input)
'            arrParam(2).Value = CONFIGUACION.NO_PUERTO
'            arrParam(3) = New OracleParameter("NO_USUARIO", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(3).Value = CONFIGUACION.NO_USUARIO
'            arrParam(4) = New OracleParameter("NO_CLAVE", OracleDbType.NVarchar2, 50, ParameterDirection.Input)
'            arrParam(4).Value = CONFIGUACION.NO_CLAVE
'            arrParam(5) = New OracleParameter("CO_CONFIGURACION", OracleDbType.Int32, ParameterDirection.InputOutput)
'            arrParam(5).Value = CONFIGUACION.CO_CONFIGURACION

'            arrParam(6) = New OracleParameter("NO_USU_CRE", OracleDbType.Int32, ParameterDirection.Input)
'            arrParam(6).Value = CONFIGUACION.NO_USU_CRE
'            OracleHelper.EjecutarQR("CONFIGUACION_edit", arrParam)
'            Return arrParam(0).Value
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function edit_Est_Reg(ByVal param As Object) As Object Implements IInterfaz.edit_Est_Reg
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(2) {}
'        Try
'            arrParam(0) = New OracleParameter("CO_CONFIGURACION", OracleDbType.Int32, ParameterDirection.InputOutput)
'            arrParam(0).Value = CONFIGUACION.CO_CONFIGURACION

'            arrParam(1) = New OracleParameter("ID_EST_REG", OracleDbType.Int32, ParameterDirection.Input)
'            arrParam(1).Value = CONFIGUACION.ID_EST_REG
'            arrParam(2) = New OracleParameter("NO_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
'            arrParam(2).Value = CONFIGUACION.NO_USU_MOD
'            OracleHelper.EjecutarQR("CONFIGUACION_edit_est", arrParam)
'            Return arrParam(0).Value
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Acceso a Datos para eliminar un Registro
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function Eliminar(ByVal param As Object) As Object Implements IInterfaz.Eliminar
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
'        Try
'            arrParam(0) = New OracleParameter("CO_CONFIGURACION", OracleDbType.Int32, ParameterDirection.InputOutput)
'            arrParam(0).Value = CONFIGUACION.CO_CONFIGURACION

'            arrParam(1) = New OracleParameter("NO_USU_MOD", OracleDbType.Varchar2, 30, ParameterDirection.Input)
'            arrParam(1).Value = CONFIGUACION.NO_USU_MOD
'            OracleHelper.EjecutarQR("CONFIGUACION_del", arrParam)
'            Return arrParam(0).Value
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Acceso a Datos para listar todos lo registros
'    ''' </summary>
'    ''' <param name="param"></param>
'    ''' <returns></returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function lst(ByVal param As Object) As Object Implements IInterfaz.lst
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(0) {}
'        Try
'            arrParam(0) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
'            Return OracleHelper.ObtenerDT("pkg_CONFIGUACION.lst", arrParam)
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'    ''' -----------------------------------------------------------------------------
'    ''' <summary>
'    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
'    ''' </summary>
'    ''' <param name="param">Parametros con los criterios de busqueda</param>
'    ''' <returns>Retorna un registro (DataReader)</returns>
'    ''' <remarks>
'    ''' </remarks>
'    ''' <history>
'    ''' 	[Jonatan Abregu Chalco]	08/01/2009	Created
'    ''' </history>
'    ''' -----------------------------------------------------------------------------
'    Public Function ID(ByVal cn As OracleConnection, ByVal param As Object) As Object Implements IInterfaz.ID
'        Dim CONFIGUACION As BE.BE_CONFIGURACION = CType(param, BE.BE_CONFIGURACION)
'        Dim arrParam() As OracleParameter = New OracleParameter(1) {}
'        Try
'            arrParam(0) = New OracleParameter("CO_CONFIGURACION", OracleDbType.Int32, ParameterDirection.InputOutput)
'            arrParam(0).Value = CONFIGUACION.CO_CONFIGURACION
'            arrParam(1) = New OracleParameter("RC", OracleDbType.RefCursor, ParameterDirection.Output)
'            Return OracleHelper.ObtenerDR(cn, "pkg_CONFIGUACION.id", arrParam)
'        Catch ex As Exception
'            Throw ex
'        Finally
'            CONFIGUACION.Dispose()
'            CONFIGUACION = Nothing
'        End Try
'    End Function

'End Class