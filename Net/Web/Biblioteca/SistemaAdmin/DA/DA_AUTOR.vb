Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' PROJECT	 : DA
''' CLASS	 : DA_AUTOR
'''
''' -----------------------------------------------------------------------------
''' <SUMMARY>
'''
''' </SUMMARY>
''' <REMARKS>
''' </REMARKS>
''' <HISTORY>
''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
''' </HISTORY>
''' -----------------------------------------------------------------------------
Public Class DA_AUTOR
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    '''   PROCEDIMIENTO DE ACCESO A DATOS PARA AGREGAR UN NUEVO REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="CN"></PARAM>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(6) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_AUTOR.ID_AUTOR
            ARRPARAM(1) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 300)
            ARRPARAM(1).Value = BE_AUTOR.TX_AUTOR
            ARRPARAM(2) = New SqlParameter("ID_TIPO_AUTOR", SqlDbType.Int)
            ARRPARAM(2).Value = BE_AUTOR.ID_TIPO_AUTOR
            ARRPARAM(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            ARRPARAM(3).Value = BE_AUTOR.TX_URL
            ARRPARAM(4) = New SqlParameter("TX_COMENTARIO", SqlDbType.VarChar, 500)
            ARRPARAM(4).Value = BE_AUTOR.TX_COMENTARIO
            ARRPARAM(5) = New SqlParameter("FE_NACIMIENTO", SqlDbType.VarChar, 8)
            ARRPARAM(5).Value = BE_AUTOR.FE_NACIMIENTO
            ARRPARAM(6) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            ARRPARAM(6).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("AUTOR_ADD", ARRPARAM)
            Return CType(ARRPARAM(0).Value, Integer)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    '''   PROCEDIMIENTO DE ACCESO A DATOS PARA EDITAR EL REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="CN"></PARAM>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(6) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Value = BE_AUTOR.ID_AUTOR
            ARRPARAM(1) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 300)
            ARRPARAM(1).Value = BE_AUTOR.TX_AUTOR
            ARRPARAM(2) = New SqlParameter("ID_TIPO_AUTOR", SqlDbType.Int)
            ARRPARAM(2).Value = BE_AUTOR.ID_TIPO_AUTOR
            ARRPARAM(3) = New SqlParameter("TX_URL", SqlDbType.VarChar, 250)
            ARRPARAM(3).Value = BE_AUTOR.TX_URL
            ARRPARAM(4) = New SqlParameter("TX_COMENTARIO", SqlDbType.VarChar, 500)
            ARRPARAM(4).Value = BE_AUTOR.TX_COMENTARIO
            ARRPARAM(5) = New SqlParameter("FE_NACIMIENTO", SqlDbType.VarChar, 8)
            ARRPARAM(5).Value = BE_AUTOR.FE_NACIMIENTO
            ARRPARAM(6) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(6).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("AUTOR_EDIT", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA CAMBIAR DE ESTADO AL REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal BE_AUTOR As BE_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(2) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Value = BE_AUTOR.ID_AUTOR
            ARRPARAM(1) = New SqlParameter("ID_EST_REG", SqlDbType.Int)
            ARRPARAM(1).Value = BE_AUTOR.ID_EST_REG
            ARRPARAM(2) = New SqlParameter("TX_USU_MOD", SqlDbType.VarChar, 30)
            ARRPARAM(2).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("AUTOR_EDIT_EST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA ELIMINAR UN REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Value = BE_AUTOR.ID_AUTOR
            ARRPARAM(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            ARRPARAM(1).Value = MEE.TX_USUARIO
            DataHelper.EjecutarQR("AUTOR_DEL", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA LISTAR TODOS LO REGISTROS
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(2) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_TIPO_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Value = BE_AUTOR.ID_TIPO_AUTOR
            ARRPARAM(1) = New SqlParameter("TX_AUTOR", SqlDbType.VarChar, 100)
            ARRPARAM(1).Value = BE_AUTOR.TX_AUTOR
            Return DataHelper.ObtenerDR(CN, "PKG_AUTOR_LST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA LISTAR UN REGISTRO POR SU CODIGO UNICO (PRIMARY KEY)
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_AUTOR">PARAMETROS CON LOS CRITERIOS DE BUSQUEDA</PARAM>
    ''' <RETURNS>RETORNA UN REGISTRO (DATAREADER)</RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_AUTOR", SqlDbType.Int)
            ARRPARAM(0).Value = BE_AUTOR.ID_AUTOR
            Return DataHelper.ObtenerDR(CN, "PKG_AUTOR_ID", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' 
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_AUTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	27/03/2009	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function LST_ACTIVOS(ByVal CN As SqlConnection, ByVal BE_AUTOR As BE_AUTOR) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(0) {}
        Try
            Return DataHelper.ObtenerDR(CN, "PKG_AUTOR_LST_ACTIVOS", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function


End Class
