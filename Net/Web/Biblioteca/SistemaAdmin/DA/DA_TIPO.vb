Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports UTILITARIO.Funciones, BE, BE.BE_BASE
Public Class DA_TIPO
    Inherits DA_BASE
    Public Function ADD(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Direction = ParameterDirection.InputOutput
            arrParam(0).Value = BE_TIPO.ID_TIPO
            arrParam(1) = New SqlParameter("ID_GRUPO", SqlDbType.Int)
            arrParam(1).Value = BE_TIPO.ID_GRUPO
            arrParam(2) = New SqlParameter("TX_TIPO", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_TIPO.TX_TIPO
            arrParam(3) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            arrParam(4) = New SqlParameter("TX_SIGLA", SqlDbType.Char, 6)
            arrParam(4).Value = BE_TIPO.TX_SIGLA
            DataHelper.EjecutarQR("TIPO_ADD", arrParam)
            Return Dame_Entero(arrParam(0).Value)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function EDIT(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(4) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_TIPO
            arrParam(1) = New SqlParameter("TX_TIPO", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_TIPO.TX_TIPO
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            arrParam(3) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            arrParam(3).Value = BE_TIPO.ID_EST_REG
            arrParam(4) = New SqlParameter("TX_SIGLA", SqlDbType.Char, 6)
            arrParam(4).Value = BE_TIPO.TX_SIGLA
            DataHelper.EjecutarQR("TIPO_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_TIPO
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("TIPO_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_GRUPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_GRUPO
            arrParam(1) = New SqlParameter("TX_TIPO", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_TIPO.TX_TIPO
            Return DataHelper.ObtenerDR(cn, "PKG_TIPOS_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ID(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_TIPO
            Return DataHelper.ObtenerDR(cn, "PKG_TIPOS_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Function EDIT_EST(ByVal BE_TIPO As BE_TIPO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_TIPO
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Char, 1)
            arrParam(1).Value = BE_TIPO.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 100)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("TIPO_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST_ACTIVOS(ByVal cn As SqlConnection, ByVal BE_TIPO As BE_TIPO) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_GRUPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_GRUPO
            Return DataHelper.ObtenerDR(cn, "PKG_TIPOS_LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="BE_TIPO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	28/02/2012	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function SET_DEFAULT(ByVal BE_TIPO As BE_TIPO) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(3) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO", SqlDbType.Int)
            arrParam(0).Value = BE_TIPO.ID_TIPO
            arrParam(1) = New SqlParameter("ID_GRUPO", SqlDbType.Int)
            arrParam(1).Value = BE_TIPO.ID_GRUPO
            arrParam(2) = New SqlParameter("FL_DEFAULT", SqlDbType.Char, 1)
            arrParam(2).Value = BE_TIPO.FL_DEFAULT
            arrParam(3) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(3).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("TIPO_SET_DEFAULT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
