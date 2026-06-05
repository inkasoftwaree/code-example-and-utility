Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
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
Public Class DA_DETALLE_DATA_TMP
    Inherits DA_BASE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Acceso a Datos para eliminar un Registro
    ''' </summary>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL() As Integer
        Try
            OracleHelper.EjecutarQR("tbl_detalle_data_tmp_del")
        Catch ex As Exception
            Throw ex
        End Try
    End Function


End Class