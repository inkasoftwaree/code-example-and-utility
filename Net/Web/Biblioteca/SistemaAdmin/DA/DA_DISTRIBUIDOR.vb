Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' Project	 : DA_CEDIE
''' Class	 : DA_DISTRIBUIDOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_DISTRIBUIDOR
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(7) {}
        Try
            arrParam(0) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_DISTRIBUIDOR.ID_DISTRIBUIDOR
            arrParam(1) = New SqlParameter("TX_DISTRIBUIDOR", SqlDbType.VarChar, 150)
            arrParam(1).Value = BE_DISTRIBUIDOR.TX_DISTRIBUIDOR
            arrParam(2) = New SqlParameter("TX_DIRECCION", SqlDbType.VarChar, 250)
            arrParam(2).Value = BE_DISTRIBUIDOR.TX_DIRECCION
            arrParam(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(3).Value = BE_DISTRIBUIDOR.TX_URL
            arrParam(4) = New SqlParameter("ID_PAIS", SqlDbType.Int)
            arrParam(4).Value = BE_DISTRIBUIDOR.ID_PAIS
            arrParam(5) = New SqlParameter("TX_CIUDAD", SqlDbType.VarChar, 150)
            arrParam(5).Value = BE_DISTRIBUIDOR.TX_CIUDAD
            arrParam(6) = New SqlParameter("TX_COMENTARIO", SqlDbType.VarChar, 500)
            arrParam(6).Value = BE_DISTRIBUIDOR.TX_COMENTARIO
            arrParam(7) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(7).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DISTRIBUIDOR_add", arrParam)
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
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(7) {}
        Try
            arrParam(0) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(0).Value = BE_DISTRIBUIDOR.ID_DISTRIBUIDOR
            arrParam(1) = New SqlParameter("TX_DISTRIBUIDOR", SqlDbType.VarChar, 150)
            arrParam(1).Value = BE_DISTRIBUIDOR.TX_DISTRIBUIDOR
            arrParam(2) = New SqlParameter("TX_DIRECCION", SqlDbType.VarChar, 250)
            arrParam(2).Value = BE_DISTRIBUIDOR.TX_DIRECCION
            arrParam(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(3).Value = BE_DISTRIBUIDOR.TX_URL
            arrParam(4) = New SqlParameter("ID_PAIS", SqlDbType.Int)
            arrParam(4).Value = BE_DISTRIBUIDOR.ID_PAIS
            arrParam(5) = New SqlParameter("TX_CIUDAD", SqlDbType.VarChar, 150)
            arrParam(5).Value = BE_DISTRIBUIDOR.TX_CIUDAD
            arrParam(6) = New SqlParameter("TX_COMENTARIO", SqlDbType.VarChar, 500)
            arrParam(6).Value = BE_DISTRIBUIDOR.TX_COMENTARIO
            arrParam(7) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(7).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DISTRIBUIDOR_edit", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(0).Value = BE_DISTRIBUIDOR.ID_DISTRIBUIDOR
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DISTRIBUIDOR_del", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("TX_DISTRIBUIDOR", SqlDbType.VarChar, 100)
            arrParam(0).Value = BE_DISTRIBUIDOR.TX_DISTRIBUIDOR
            Return DataHelper.ObtenerDR(cn, "pkg_DISTRIBUIDOR_lst", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	03/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function id(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(0).Value = BE_DISTRIBUIDOR.ID_DISTRIBUIDOR
            Return DataHelper.ObtenerDR(cn, "pkg_DISTRIBUIDOR_id", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	27/03/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function lst_activos(ByVal cn As SqlConnection, ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(cn, "pkg_DISTRIBUIDOR_lst_activos", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_DISTRIBUIDOR"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/09/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_DISTRIBUIDOR As BE_DISTRIBUIDOR) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_DISTRIBUIDOR", SqlDbType.Int)
            arrParam(0).Value = BE_DISTRIBUIDOR.ID_DISTRIBUIDOR
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(1).Value = BE_DISTRIBUIDOR.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("DISTRIBUIDOR_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


End Class