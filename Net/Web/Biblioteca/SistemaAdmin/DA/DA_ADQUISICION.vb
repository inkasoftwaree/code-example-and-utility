Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_ADQUISICION
    Inherits DA_BASE
    Public Function ADD(ByVal CN As SqlConnection, ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(11) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ADQUISICION.ID_ADQUISICION
            ARRPARAM(1) = New SqlParameter("NU_ADQUISICION", SqlDbType.Int)
            ARRPARAM(1).Value = BE_ADQUISICION.NU_ADQUISICION
            ARRPARAM(2) = New SqlParameter("FE_ADQUISICION", SqlDbType.VarChar, 8)
            ARRPARAM(2).Value = BE_ADQUISICION.FE_ADQUISICION
            ARRPARAM(3) = New SqlParameter("TX_OBSERVACION", SqlDbType.VarChar, 100)
            ARRPARAM(3).Value = BE_ADQUISICION.TX_OBSERVACION
            ARRPARAM(4) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            ARRPARAM(4).Value = BE_ADQUISICION.ID_MATERIAL
            ARRPARAM(5) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            ARRPARAM(5).Value = BE_ADQUISICION.ID_TIPO_MATERIAL
            ARRPARAM(6) = New SqlParameter("ID_FORMA_INGRESO", SqlDbType.Int)
            ARRPARAM(6).Value = BE_ADQUISICION.ID_FORMA_INGRESO
            ARRPARAM(7) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            ARRPARAM(7).Value = MEE.TX_USUARIO
            ARRPARAM(8) = New SqlParameter("TX_VOLUMEN", SqlDbType.VarChar, 15)
            ARRPARAM(8).Value = BE_ADQUISICION.TX_VOLUMEN
            ARRPARAM(9) = New SqlParameter("TX_ANO", SqlDbType.VarChar, 4)
            ARRPARAM(9).Value = BE_ADQUISICION.TX_ANO
            ARRPARAM(10) = New SqlParameter("TX_PERIODO", SqlDbType.VarChar, 15)
            ARRPARAM(10).Value = BE_ADQUISICION.TX_PERIODO
            ARRPARAM(11) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            ARRPARAM(11).Value = BE_ADQUISICION.ID_UBICACION
            If Not CN Is Nothing Then
                DataHelper.EjecutarQRTx(CType(CN, SqlConnection), "ADQUISICION_ADD", ARRPARAM)
            Else
                DataHelper.EjecutarQR("ADQUISICION_ADD", ARRPARAM)
            End If
            Return CType(ARRPARAM(0).Value, Integer)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function EDIT(ByVal CN As SqlConnection, ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(9) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ADQUISICION.ID_ADQUISICION
            ARRPARAM(1) = New SqlParameter("NU_ADQUISICION", SqlDbType.Int)
            ARRPARAM(1).Value = BE_ADQUISICION.NU_ADQUISICION
            ARRPARAM(2) = New SqlParameter("FE_ADQUISICION", SqlDbType.VarChar, 8)
            ARRPARAM(2).Value = BE_ADQUISICION.FE_ADQUISICION
            ARRPARAM(3) = New SqlParameter("TX_OBSERVACION", SqlDbType.VarChar, 100)
            ARRPARAM(3).Value = BE_ADQUISICION.TX_OBSERVACION
            ARRPARAM(4) = New SqlParameter("ID_FORMA_INGRESO", SqlDbType.Int)
            ARRPARAM(4).Value = BE_ADQUISICION.ID_FORMA_INGRESO
            ARRPARAM(5) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(5).Value = MEE.TX_USUARIO
            ARRPARAM(6) = New SqlParameter("TX_VOLUMEN", SqlDbType.VarChar, 15)
            ARRPARAM(6).Value = BE_ADQUISICION.TX_VOLUMEN
            ARRPARAM(7) = New SqlParameter("TX_ANO", SqlDbType.VarChar, 4)
            ARRPARAM(7).Value = BE_ADQUISICION.TX_ANO
            ARRPARAM(8) = New SqlParameter("TX_PERIODO", SqlDbType.VarChar, 15)
            ARRPARAM(8).Value = BE_ADQUISICION.TX_PERIODO
            ARRPARAM(9) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            ARRPARAM(9).Value = BE_ADQUISICION.ID_UBICACION
            If Not CN Is Nothing Then
                DataHelper.EjecutarQRTx(CType(CN, SqlConnection), "ADQUISICION_EDIT", ARRPARAM)
            Else
                DataHelper.EjecutarQR("ADQUISICION_EDIT", ARRPARAM)
            End If
            Return CType(ARRPARAM(0).Value, Integer)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function DEL(ByVal CN As SqlConnection, ByVal BE_ADQUISICION As BE_ADQUISICION) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(0) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ADQUISICION.ID_ADQUISICION
            Return DataHelper.EjecutarQR("ADQUISICION_DEL", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function LST(ByVal CN As SqlConnection, ByVal BE_ADQUISICION As BE_ADQUISICION) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ADQUISICION.ID_MATERIAL
            Return DataHelper.ObtenerDR(CN, "PKG_ADQUISICION_LST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function ID(ByVal CN As SqlConnection, ByVal BE_ADQUISICION As BE_ADQUISICION) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ADQUISICION.ID_ADQUISICION
            Return DataHelper.ObtenerDR(CN, "PKG_ADQUISICION_ID", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function NU_ADQUISICION(ByVal CN As SqlConnection) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(CN, "PKG_ADQUISICION_NU_ADQUISICION", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
End Class

