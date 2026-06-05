Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.BN.FTP, JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.DA
''' Class	 : DA_PROCESO
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class DA_VALIDACIONES
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Copia la data 
    ''' </summary>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Copia_Data() As Integer
        Try
            OracleHelper.EjecutarQR("pkg_validaciones.sp_copia_data")
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Copia la data 
    ''' </summary>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function Calcula_Resumen() As Integer
        Try
            OracleHelper.EjecutarQR("pkg_validaciones.sp_calcula_resumen")
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class