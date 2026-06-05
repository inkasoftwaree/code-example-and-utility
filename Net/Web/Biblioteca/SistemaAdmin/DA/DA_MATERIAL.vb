Option Strict On
Option Explicit On 
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
Public Class DA_MATERIAL
    Inherits DA_BASE

    Public Function ADD(ByVal cn As SqlTransaction, ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(30) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(2) = New SqlParameter("SIG_FG_COLECCION", SqlDbType.VarChar, 1)
            arrParam(2).Value = BE_MATERIAL.SIG_FG_COLECCION
            arrParam(3) = New SqlParameter("SIG_TX_CLASIFICACION", SqlDbType.VarChar, 50)
            arrParam(3).Value = BE_MATERIAL.SIG_TX_CLASIFICACION
            arrParam(4) = New SqlParameter("SIG_TX_NOTACION_INTERNA", SqlDbType.VarChar, 30)
            arrParam(4).Value = BE_MATERIAL.SIG_TX_NOTACION_INTERNA
            arrParam(5) = New SqlParameter("SIG_TX_NUM_EDICION", SqlDbType.VarChar, 20)
            arrParam(5).Value = BE_MATERIAL.SIG_TX_NUM_EDICION
            arrParam(6) = New SqlParameter("SIG_TX_ANO", SqlDbType.VarChar, 15)
            arrParam(6).Value = BE_MATERIAL.SIG_TX_ANO
            arrParam(7) = New SqlParameter("SIG_TX_PREFIJO", SqlDbType.VarChar, 15)
            arrParam(7).Value = BE_MATERIAL.SIG_TX_PREFIJO
            arrParam(8) = New SqlParameter("DES_TX_TOMO", SqlDbType.VarChar, 15)
            arrParam(8).Value = BE_MATERIAL.DES_TX_TOMO
            arrParam(9) = New SqlParameter("DES_ID_TIPO_MEDIO", SqlDbType.Int)
            arrParam(9).Value = BE_MATERIAL.DES_ID_TIPO_MEDIO
            arrParam(10) = New SqlParameter("DES_TX_PAGINA", SqlDbType.VarChar, 15)
            arrParam(10).Value = BE_MATERIAL.DES_TX_PAGINA
            arrParam(11) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 80)
            arrParam(11).Value = BE_MATERIAL.PIE_TX_CIUDAD
            arrParam(12) = New SqlParameter("PIE_ID_EDITORIAL", SqlDbType.Int)
            arrParam(12).Value = BE_MATERIAL.PIE_ID_EDITORIAL
            arrParam(13) = New SqlParameter("PIE_TX_ANO", SqlDbType.VarChar, 15)
            arrParam(13).Value = BE_MATERIAL.PIE_TX_ANO
            arrParam(14) = New SqlParameter("SER_TX_NOM_COLECCION", SqlDbType.VarChar, 50)
            arrParam(14).Value = BE_MATERIAL.SER_TX_NOM_COLECCION
            arrParam(15) = New SqlParameter("SER_TX_SUBSERIE", SqlDbType.VarChar, 100)
            arrParam(15).Value = BE_MATERIAL.SER_TX_SUBSERIE
            arrParam(16) = New SqlParameter("TX_TITULO", SqlDbType.VarChar, 500)
            arrParam(16).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(17) = New SqlParameter("TX_EDICION", SqlDbType.VarChar, 200)
            arrParam(17).Value = BE_MATERIAL.TX_EDICION
            arrParam(18) = New SqlParameter("TX_NOTACION_GENERAL", SqlDbType.VarChar, 500)
            arrParam(18).Value = BE_MATERIAL.TX_NOTACION_GENERAL
            arrParam(19) = New SqlParameter("TX_ISBN", SqlDbType.VarChar, 50)
            arrParam(19).Value = BE_MATERIAL.TX_ISBN
            arrParam(20) = New SqlParameter("TX_ISSN", SqlDbType.VarChar, 12)
            arrParam(20).Value = BE_MATERIAL.TX_ISSN
            arrParam(21) = New SqlParameter("TX_RESUMEN", SqlDbType.VarChar, 1000)
            arrParam(21).Value = BE_MATERIAL.TX_RESUMEN
            arrParam(22) = New SqlParameter("ID_PERIODICIDAD", SqlDbType.Int)
            arrParam(22).Value = BE_MATERIAL.ID_PERIODICIDAD
            arrParam(23) = New SqlParameter("FE_PUBLICACION", SqlDbType.Char, 8)
            arrParam(23).Value = BE_MATERIAL.FE_PUBLICACION
            arrParam(24) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            arrParam(24).Value = MEE.TX_USUARIO
            arrParam(25) = New SqlParameter("PUB_PERIODICA_ID_EDITOR", SqlDbType.Int)
            arrParam(25).Value = BE_MATERIAL.PUB_PERIODICA_ID_EDITOR
            arrParam(26) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(26).Value = BE_MATERIAL.ID_FUENTE
            arrParam(27) = New SqlParameter("ID_SECCION", SqlDbType.Int)
            arrParam(27).Value = BE_MATERIAL.ID_SECCION
            arrParam(28) = New SqlParameter("NU_PAGINA_INICIAL", SqlDbType.Int)
            arrParam(28).Value = BE_MATERIAL.NU_PAGINA_INICIAL
            arrParam(29) = New SqlParameter("NU_PAGINA_FINAL", SqlDbType.Int)
            arrParam(29).Value = BE_MATERIAL.NU_PAGINA_FINAL
            arrParam(30) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(30).Value = BE_MATERIAL.TX_URL
            DataHelper.EjecutarQRTx(cn, "MATERIAL_ADD", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function EDIT(ByVal cn As SqlTransaction, ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(30) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(1).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(2) = New SqlParameter("SIG_FG_COLECCION", SqlDbType.Char, 1)
            arrParam(2).Value = BE_MATERIAL.SIG_FG_COLECCION
            arrParam(3) = New SqlParameter("SIG_TX_CLASIFICACION", SqlDbType.VarChar, 50)
            arrParam(3).Value = BE_MATERIAL.SIG_TX_CLASIFICACION
            arrParam(4) = New SqlParameter("SIG_TX_NOTACION_INTERNA", SqlDbType.VarChar, 30)
            arrParam(4).Value = BE_MATERIAL.SIG_TX_NOTACION_INTERNA
            arrParam(5) = New SqlParameter("SIG_TX_NUM_EDICION", SqlDbType.VarChar, 20)
            arrParam(5).Value = BE_MATERIAL.SIG_TX_NUM_EDICION
            arrParam(6) = New SqlParameter("SIG_TX_ANO", SqlDbType.VarChar, 15)
            arrParam(6).Value = BE_MATERIAL.SIG_TX_ANO
            arrParam(7) = New SqlParameter("SIG_TX_PREFIJO", SqlDbType.VarChar, 15)
            arrParam(7).Value = BE_MATERIAL.SIG_TX_PREFIJO
            arrParam(8) = New SqlParameter("DES_TX_TOMO", SqlDbType.VarChar, 15)
            arrParam(8).Value = BE_MATERIAL.DES_TX_TOMO
            arrParam(9) = New SqlParameter("DES_ID_TIPO_MEDIO", SqlDbType.Int)
            arrParam(9).Value = BE_MATERIAL.DES_ID_TIPO_MEDIO
            arrParam(10) = New SqlParameter("DES_TX_PAGINA", SqlDbType.VarChar, 15)
            arrParam(10).Value = BE_MATERIAL.DES_TX_PAGINA
            arrParam(11) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 80)
            arrParam(11).Value = BE_MATERIAL.PIE_TX_CIUDAD
            arrParam(12) = New SqlParameter("PIE_ID_EDITORIAL", SqlDbType.Int)
            arrParam(12).Value = BE_MATERIAL.PIE_ID_EDITORIAL
            arrParam(13) = New SqlParameter("PIE_TX_ANO", SqlDbType.VarChar, 15)
            arrParam(13).Value = BE_MATERIAL.PIE_TX_ANO
            arrParam(14) = New SqlParameter("SER_TX_NOM_COLECCION", SqlDbType.VarChar, 50)
            arrParam(14).Value = BE_MATERIAL.SER_TX_NOM_COLECCION
            arrParam(15) = New SqlParameter("SER_TX_SUBSERIE", SqlDbType.VarChar, 100)
            arrParam(15).Value = BE_MATERIAL.SER_TX_SUBSERIE
            arrParam(16) = New SqlParameter("tx_titulo", SqlDbType.VarChar, 500)
            arrParam(16).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(17) = New SqlParameter("TX_EDICION", SqlDbType.VarChar, 200)
            arrParam(17).Value = BE_MATERIAL.TX_EDICION
            arrParam(18) = New SqlParameter("TX_NOTACION_GENERAL", SqlDbType.VarChar, 500)
            arrParam(18).Value = BE_MATERIAL.TX_NOTACION_GENERAL
            arrParam(19) = New SqlParameter("TX_ISBN", SqlDbType.VarChar, 50)
            arrParam(19).Value = BE_MATERIAL.TX_ISBN
            arrParam(20) = New SqlParameter("TX_ISSN", SqlDbType.VarChar, 12)
            arrParam(20).Value = BE_MATERIAL.TX_ISSN
            arrParam(21) = New SqlParameter("TX_RESUMEN", SqlDbType.VarChar, 1000)
            arrParam(21).Value = BE_MATERIAL.TX_RESUMEN
            arrParam(22) = New SqlParameter("ID_PERIODICIDAD", SqlDbType.Int)
            arrParam(22).Value = BE_MATERIAL.ID_PERIODICIDAD
            arrParam(23) = New SqlParameter("FE_PUBLICACION", SqlDbType.Char, 8)
            arrParam(23).Value = BE_MATERIAL.FE_PUBLICACION
            arrParam(24) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(24).Value = MEE.TX_USUARIO
            arrParam(25) = New SqlParameter("PUB_PERIODICA_ID_EDITOR", SqlDbType.Int)
            arrParam(25).Value = BE_MATERIAL.PUB_PERIODICA_ID_EDITOR
            arrParam(26) = New SqlParameter("ID_FUENTE", SqlDbType.Int)
            arrParam(26).Value = BE_MATERIAL.ID_FUENTE
            arrParam(27) = New SqlParameter("ID_SECCION", SqlDbType.Int)
            arrParam(27).Value = BE_MATERIAL.ID_SECCION
            arrParam(28) = New SqlParameter("NU_PAGINA_INICIAL", SqlDbType.Int)
            arrParam(28).Value = BE_MATERIAL.NU_PAGINA_INICIAL
            arrParam(29) = New SqlParameter("NU_PAGINA_FINAL", SqlDbType.Int)
            arrParam(29).Value = BE_MATERIAL.NU_PAGINA_FINAL
            arrParam(30) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            arrParam(30).Value = BE_MATERIAL.TX_URL
            DataHelper.EjecutarQRTx(cn, "MATERIAL_EDIT", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function DEL(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("MATERIAL_DEL", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(13) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO", SqlDbType.VarChar, 100)
            arrParam(1).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_MATERIAL.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("PIE_TX_CIUDAD", SqlDbType.VarChar, 100)
            arrParam(4).Value = BE_MATERIAL.PIE_TX_CIUDAD
            arrParam(5) = New SqlParameter("PIE_TX_EDITORIAL", SqlDbType.VarChar, 100)
            arrParam(5).Value = BE_MATERIAL.PIE_TX_EDITORIAL
            arrParam(6) = New SqlParameter("TX_SIGNATURA_BUSQUEDA", SqlDbType.VarChar, 100)
            arrParam(6).Value = BE_MATERIAL.TX_SIGNATURA_BUSQUEDA
            arrParam(7) = New SqlParameter("TX_TODOS_CAMPOS", SqlDbType.VarChar, 100)
            arrParam(7).Value = BE_MATERIAL.TX_TODOS
            arrParam(8) = New SqlParameter("ID_MATERIAL_INICIAL", SqlDbType.Int)
            arrParam(8).Value = BE_MATERIAL.ID_MATERIAL_INICIAL
            arrParam(9) = New SqlParameter("ID_MATERIAL_FINAL", SqlDbType.Int)
            arrParam(9).Value = BE_MATERIAL.ID_MATERIAL_FINAL
            arrParam(10) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            arrParam(10).Value = BE_MATERIAL.ID_AUTOR
            arrParam(11) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            arrParam(11).Value = BE_MATERIAL.ID_DESCRIPTOR
            arrParam(12) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            arrParam(12).Value = BE_MATERIAL.ID_UBICACION
            Return DataHelper.ObtenerDR(cn, "PKG_MATERIAL_LST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ID(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            Return DataHelper.ObtenerDR(cn, "PKG_MATERIAL_ID", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function EDIT_EST(ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Dim arrParam() As SqlParameter = New SqlParameter(2) {}
        Try
            arrParam(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(1) = New SqlParameter("ID_EST_REG", SqlDbType.Char, 1)
            arrParam(1).Value = BE_MATERIAL.ID_EST_REG
            arrParam(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            arrParam(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("MATERIAL_EDIT_EST", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST_ACTIVOS(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(8) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO", SqlDbType.VarChar, 150)
            arrParam(1).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_MATERIAL.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("TX_TODOS_CAMPOS", SqlDbType.VarChar, 200)
            arrParam(4).Value = BE_MATERIAL.TX_TODOS
            arrParam(5) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(5).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(6) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            arrParam(6).Value = BE_MATERIAL.ID_UBICACION
            arrParam(7) = New SqlParameter("TX_SIGNATURA_BUSQUEDA", SqlDbType.VarChar, 50)
            arrParam(7).Value = BE_MATERIAL.TX_SIGNATURA_BUSQUEDA
            Return DataHelper.ObtenerDR(cn, "PKG_MATERIAL_LST_ACTIVOS", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST_ACTIVOS_ADQUISICIONES(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(8) {}
        Try
            arrParam(0) = New SqlParameter("ID_TIPO_MATERIAL", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_TIPO_MATERIAL
            arrParam(1) = New SqlParameter("TX_TITULO", SqlDbType.VarChar, 150)
            arrParam(1).Value = BE_MATERIAL.TX_TITULO_MATERIAL
            arrParam(2) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 100)
            arrParam(2).Value = BE_MATERIAL.TX_AUTOR_MATERIAL
            arrParam(3) = New SqlParameter("TX_DESCRIPTOR", SqlDbType.VarChar, 100)
            arrParam(3).Value = BE_MATERIAL.TX_DESCRIPTOR
            arrParam(4) = New SqlParameter("TX_TODOS_CAMPOS", SqlDbType.VarChar, 200)
            arrParam(4).Value = BE_MATERIAL.TX_TODOS
            arrParam(5) = New SqlParameter("ID_MATERIAL", SqlDbType.Int)
            arrParam(5).Value = BE_MATERIAL.ID_MATERIAL
            arrParam(6) = New SqlParameter("ID_UBICACION", SqlDbType.Int)
            arrParam(6).Value = BE_MATERIAL.ID_UBICACION
            arrParam(7) = New SqlParameter("TX_SIGNATURA_BUSQUEDA", SqlDbType.VarChar, 50)
            arrParam(7).Value = BE_MATERIAL.TX_SIGNATURA_BUSQUEDA
            Return DataHelper.ObtenerDR(cn, "PKG_MATERIAL_LST_ACTIVOS_ADQUISICIONES", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function LST_X_ADQUISICION(ByVal cn As SqlConnection, ByVal BE_MATERIAL As BE_MATERIAL) As SqlDataReader
        Dim arrParam() As SqlParameter = New SqlParameter(1) {}
        Try
            arrParam(0) = New SqlParameter("ID_ADQUISICION", SqlDbType.Int)
            arrParam(0).Value = BE_MATERIAL.ID_ADQUISICION
            Return DataHelper.ObtenerDR(cn, "PKG_MATERIAL_LST_X_ADQUISICION", arrParam)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function ID_MATERIAL(ByVal tr As SqlTransaction) As SqlDataReader
        'Dim ARRPARAM() As SqlParameter = New SqlParameter(0) {}
        Try
            'ARRPARAM(0) = New SqlParameter("ID_MATERIAL", SqlDbType.Int, ParameterDirection.Output)
            Return DataHelper.ObtenerDR(tr, "PKG_ID_MATERIAL")
            'Return CType(ARRPARAM(0).Value, Integer)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
End Class
