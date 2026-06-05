Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.BN.FTP, JNE.DA.BN.FTP, JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : JNE.BN.FTP.BL
''' Class	 : BL_PROCESO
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
Public Class BL_VALIDACIONES
    Inherits BL_BASE
    Private data As DA_VALIDACIONES
    ''' -----------------------------------------------------------------------------
    ''' <summary>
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
            Return data.Copia_Data()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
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
            Return data.Calcula_Resumen()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub New()
        data = New DA_VALIDACIONES
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class