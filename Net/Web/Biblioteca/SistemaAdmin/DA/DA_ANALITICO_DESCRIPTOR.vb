Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports BE, BE.BE_BASE
''' -----------------------------------------------------------------------------
''' PROJECT	 : DA
''' CLASS	 : DA_ANALITICO_DESCRIPTOR
'''
''' -----------------------------------------------------------------------------
''' <SUMMARY>
'''
''' </SUMMARY>
''' <REMARKS>
''' </REMARKS>
''' <HISTORY>
''' 	[JONATAN ABREGU CHALCO]	15/01/2010	CREATED
''' </HISTORY>
''' -----------------------------------------------------------------------------
Public Class DA_ANALITICO_DESCRIPTOR
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    '''   PROCEDIMIENTO DE ACCESO A DATOS PARA AGREGAR UN NUEVO REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="CN"></PARAM>
    ''' <PARAM NAME="BE_ANALITICO_DESCRIPTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	15/01/2010	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal TR As SqlTransaction, ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(2) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_DESCRIPTOR", SqlDbType.Int)
            ARRPARAM(0).Direction = ParameterDirection.InputOutput
            ARRPARAM(0).Value = BE_ANALITICO_DESCRIPTOR.ID_DESCRIPTOR
            ARRPARAM(1) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(1).Value = BE_ANALITICO_DESCRIPTOR.ID_ANALITICO
            ARRPARAM(2) = New SqlParameter("TX_USU_CRE", SqlDbType.VarChar, 30)
            ARRPARAM(2).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("ANALITICO_DESCRIPTOR_ADD", ARRPARAM)
            Else
                DataHelper.EjecutarQRTx(TR, "ANALITICO_DESCRIPTOR_ADD", ARRPARAM)
            End If
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA ELIMINAR UN REGISTRO
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_ANALITICO_DESCRIPTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	15/01/2010	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal TR As SqlTransaction, ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As Integer
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO_DESCRIPTOR.ID_ANALITICO
            ARRPARAM(1) = New SqlParameter("TX_USU_ELI", SqlDbType.VarChar, 30)
            ARRPARAM(1).Value = MEE.TX_USUARIO
            If TR Is Nothing Then
                DataHelper.EjecutarQR("ANALITICO_DESCRIPTOR_DEL", ARRPARAM)
            Else
                DataHelper.EjecutarQRTx(TR, "ANALITICO_DESCRIPTOR_DEL", ARRPARAM)
            End If
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <SUMMARY>
    ''' PROCEDIMIENTO DE ACCESO A DATOS PARA LISTAR TODOS LO REGISTROS
    ''' </SUMMARY>
    ''' <PARAM NAME="BE_ANALITICO_DESCRIPTOR"></PARAM>
    ''' <RETURNS></RETURNS>
    ''' <REMARKS>
    ''' </REMARKS>
    ''' <HISTORY>
    ''' 	[JONATAN ABREGU CHALCO]	15/01/2010	CREATED
    ''' </HISTORY>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal CN As SqlConnection, ByVal BE_ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR) As SqlDataReader
        Dim ARRPARAM() As SqlParameter = New SqlParameter(1) {}
        Try
            ARRPARAM(0) = New SqlParameter("ID_ANALITICO", SqlDbType.Int)
            ARRPARAM(0).Value = BE_ANALITICO_DESCRIPTOR.ID_ANALITICO
            Return DataHelper.ObtenerDR(CN, "PKG_ANALITICO_DESCRIPTOR_LST", ARRPARAM)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

End Class
