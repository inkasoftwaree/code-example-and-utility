Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, UTILITARIO, UTILITARIO.Funciones, BE.BE_BASE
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
    '''   Procedimiento de Acceso a datos para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="cn"></param>
    ''' <param name="BE_CARATULA"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_CARATULA As BE_CARATULA) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(6) {}
        Try
            arrParam(0) = New SqlParameter("ID_CARATULA", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_CARATULA.ID_CARATULA
            arrParam(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_CARATULA.ID_MATERIAL
            arrParam(2) = New SqlParameter("ID_TIPO_ARCHIVO", SqlDbType.Int)
            arrParam(2).Value = BE_CARATULA.ID_TIPO_ARCHIVO
            arrParam(3) = New SqlParameter("BL_ARCHIVO", SqlDbType.Binary)
            arrParam(3).Value = BE_CARATULA.BL_ARCHIVO
            arrParam(4) = New SqlParameter("TX_FORMATO", SqlDbType.VarChar, 3)
            arrParam(4).Value = BE_CARATULA.TX_FORMATO
            arrParam(5) = New SqlParameter("TX_NOMBRE_ARCHIVO", SqlDbType.VarChar, 200)
            arrParam(5).Value = BE_CARATULA.TX_NOMBRE_ARCHIVO
            arrParam(6) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(6).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("CARATULA_ADD", arrParam)
            Return CType(arrParam(0).Value, Integer)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    '''' -----------------------------------------------------------------------------
    '''' <summary>
    '''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    '''' </summary>
    '''' <param name="BE_CARATULA"></param>
    '''' <returns></returns>
    '''' <remarks>
    '''' </remarks>
    '''' <history>
    '''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    '''' </history>
    '''' -----------------------------------------------------------------------------
    'Public Function EDIT_EST(ByVal BE_CARATULA As BE_CARATULA) As Integer
    '    Dim arrParam() As SqlParameter = New SqlParameter(3) {}
    '    Try
    '        arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
    ''arrParam(0).Direction = ParameterDirection.InputOutput
    '        arrParam(0).Value = BE_CARATULA.ID_MATERIAL
    '        arrParam(1) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
    '        arrParam(1).Value = BE_CARATULA.ID_TIPO_MATERIAL
    '        arrParam(2) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
    '        arrParam(2).Value = BE_CARATULA.ID_EST_REG
    '        arrParam(3) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
    '        arrParam(3).Value = BE_CARATULA.TX_USU_MOD
    '        DataHelper.EjecutarQR("CARATULA_edit_est", arrParam)
    '    Catch ex As Exception
    '        Throw ex
    '    End Try
    'End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_CARATULA"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_CARATULA As BE_CARATULA) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(0) {}
        Try
            arrParam(0) = New SqlParameter("ID_CARATULA", SqlDbType.Int)
            arrParam(0).Value = BE_CARATULA.ID_CARATULA
            DataHelper.EjecutarQR("CARATULA_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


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
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_CARATULA As BE_CARATULA) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(0).Value = BE_CARATULA.ID_EST_REG
            arrParam(1) = New SqlParameter("ID_CARATULA", SqlDbType.Int)
            arrParam(1).Value = BE_CARATULA.ID_CARATULA
            Return DataHelper.ObtenerDR(cn, "PKG_CARATULA_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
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
    Public Function LST_X_MATERIAL(ByVal cn As SqlConnection, ByVal BE_CARATULA As BE_CARATULA) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_CARATULA.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "PKG_CARATULA_LST_X_MATERIAL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class