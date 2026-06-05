Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_ANALITICO
    Inherits DA_BASE
    Public Function ADD(ByVal CN As SqlTransaction, ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(8) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Char, 1)
            ARRPARAM(1).Value = BE_ANALITICO.ID_TIPO_MATERIAL
            ARRPARAM(2) = New SqlParameter("TX_TITULO_ANALITICO", SqlDbType.VarChar, 200)
            ARRPARAM(2).Value = BE_ANALITICO.TX_TITULO_ANALITICO
            ARRPARAM(3) = New SqlParameter("NU_PAGINA_INI", SqlDbType.Int)
            ARRPARAM(3).Value = BE_ANALITICO.NU_PAGINA_INI
            ARRPARAM(4) = New SqlParameter("NU_PAGINA_FIN", SqlDbType.Int)
            ARRPARAM(4).Value = BE_ANALITICO.NU_PAGINA_FIN
            ARRPARAM(5) = New SqlParameter("TX_RESUMEN", SqlDbType.VarChar, 250)
            ARRPARAM(5).Value = BE_ANALITICO.TX_RESUMEN
            ARRPARAM(6) = New SqlParameter("ID_MATERI", SqlDbType.Int)
            ARRPARAM(6).Value = BE_ANALITICO.ID_MATERIAL
            ARRPARAM(7) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            ARRPARAM(7).Value = MEE.TX_USUARIO
            ARRPARAM(8) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(8).Value = BE_ANALITICO.ID_ADQUISICION
            DataHelper.EjecutarQRTx(CN, "ANALITICO_ADD", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function EDIT(ByVal CN As SqlTransaction, ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(7) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            ARRPARAM(1).Value = BE_ANALITICO.ID_MATERIAL
            ARRPARAM(2) = New SqlParameter("TX_TITULO_", SqlDbType.VarChar, 200)
            ARRPARAM(2).Value = BE_ANALITICO.TX_TITULO_ANALITICO
            ARRPARAM(3) = New SqlParameter("NU_PAGINA_INI", SqlDbType.Int)
            ARRPARAM(3).Value = BE_ANALITICO.NU_PAGINA_INI
            ARRPARAM(4) = New SqlParameter("NU_PAGINA_FIN", SqlDbType.Int)
            ARRPARAM(4).Value = BE_ANALITICO.NU_PAGINA_FIN
            ARRPARAM(5) = New SqlParameter("TX_RESUMEN", SqlDbType.VarChar, 250)
            ARRPARAM(5).Value = BE_ANALITICO.TX_RESUMEN
            ARRPARAM(6) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(6).Value = MEE.TX_USUARIO
            ARRPARAM(7) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(7).Value = BE_ANALITICO.ID_ADQUISICION
            DataHelper.EjecutarQRTx(CN, "ANALITICO_ADD", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function DEL(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("ANALITICO_DEL", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function LST(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(11) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO.ID_TIPO_MATERIAL
            ARRPARAM(1) = New SqlParameter("TX_TITULO_ANALITICO", SqlDbType.VarChar, 100)
            ARRPARAM(1).Value = BE_ANALITICO.TX_TITULO_ANALITICO
            ARRPARAM(2) = New SqlParameter("TX_AUTOR_ANALITICO", SqlDbType.VarChar, 100)
            ARRPARAM(2).Value = BE_ANALITICO.TX_AUTOR_ANALITICO
            ARRPARAM(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            ARRPARAM(3).Value = BE_ANALITICO.TX_DESCRIPTOR
            ARRPARAM(4) = New SqlParameter("TX_TODOS", SqlDbType.VarChar, 100)
            ARRPARAM(4).Value = BE_ANALITICO.TX_TODOS
            ARRPARAM(5) = New SqlParameter("ID_MATERIAL_INICIAL", SqlDbType.Int)
            ARRPARAM(5).Value = BE_ANALITICO.ID_MATERIAL_INICIAL
            ARRPARAM(6) = New SqlParameter("ID_MATERIAL_FINAL", SqlDbType.Int)
            ARRPARAM(6).Value = BE_ANALITICO.ID_MATERIAL_FINAL
            ARRPARAM(7) = New SqlParameter("FE_INICIAL", SqlDbType.Char, 8)
            ARRPARAM(7).Value = BE_ANALITICO.FE_INICIAL
            ARRPARAM(8) = New SqlParameter("FE_FINAL", SqlDbType.Char, 8)
            ARRPARAM(8).Value = BE_ANALITICO.FE_FINAL
            ARRPARAM(9) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(9).Value = BE_ANALITICO.ID_AUTOR
            ARRPARAM(10) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            ARRPARAM(10).Value = BE_ANALITICO.ID_DESCRIPTOR
            Return DataHelper.ObtenerDR(CN, "PKG_ANALITICO_LST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function ID(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO.ID_ANALITICO
            Return DataHelper.ObtenerDR(CN, "PKG_ANALITICO_ID", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function EDIT_EST(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(2) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("ID_EST_REG", SqlDbType.Char, 1)
            ARRPARAM(1).Value = BE_ANALITICO.ID_EST_REG
            ARRPARAM(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("ANALITICO_EDIT_EST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function LST_X_MATERIAL(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO.ID_MATERIAL
            Return DataHelper.ObtenerDR(CN, "PKG_ANALITICO_LST_X_MATERIAL", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function DEL_X_ADQUISICION(ByVal CN As SqlConnection, ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO.ID_ADQUISICION
            ARRPARAM(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("ANALITICO_DEL_X_ADQUISICION", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function ID_ANALITICO(ByVal tr As SqlTransaction) As SqlDataReader
        'Dim ARRPARAM() As SqlParameter = New SqlParameter(0) {}
        Try
            'ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int, ParameterDirection.Output)
            Return DataHelper.ObtenerDR(tr, "LST_ID_ANALITICO")
            'Return CType(ARRPARAM(0).Value, Integer)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
End Class

