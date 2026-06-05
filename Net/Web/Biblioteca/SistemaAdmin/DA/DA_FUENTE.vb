Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA
''' Class	 : DA_FUENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_FUENTE
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = FUENTE.ID_FUENTE
            arrParam(1) = New SqlParameter("TX_FUENTE", SqlDbType.VarChar, 150)
            arrParam(1).Value = FUENTE.TX_FUENTE
            arrParam(2) = New SqlParameter("ID_TIPO_FUENTE", SqlDbType.Int)
            arrParam(2).Value = FUENTE.ID_TIPO_FUENTE
            arrParam(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(3).Value = FUENTE.TX_URL
            arrParam(4) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("FUENTE_ADD", arrParam)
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
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(0).Value = FUENTE.ID_FUENTE
            arrParam(1) = New SqlParameter("TX_FUENTE", SqlDbType.VarChar, 150)
            arrParam(1).Value = FUENTE.TX_FUENTE
            arrParam(2) = New SqlParameter("ID_TIPO_FUENTE", SqlDbType.Int)
            arrParam(2).Value = FUENTE.ID_TIPO_FUENTE
            arrParam(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(3).Value = FUENTE.TX_URL
            arrParam(4) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(4).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("FUENTE_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal FUENTE As BE_FUENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(0).Value = FUENTE.ID_FUENTE
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(1).Value = FUENTE.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("FUENTE_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(0).Value = FUENTE.ID_FUENTE
            arrParam(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("FUENTE_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(cn, "PKG_FUENTE_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="FUENTE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVO(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(cn, "PKG_FUENTE_LST_ACTIVO", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="FUENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/08/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal cn As SqlConnection, ByVal FUENTE As BE_FUENTE) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(0).Value = FUENTE.ID_FUENTE
            Return DataHelper.ObtenerDR(cn, "PKG_FUENTE_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class