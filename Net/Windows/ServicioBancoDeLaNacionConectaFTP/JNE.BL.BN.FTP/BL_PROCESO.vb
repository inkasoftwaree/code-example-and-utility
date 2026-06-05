Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.BN.FTP, JNE.DA.BN.FTP, JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : BL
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
Public Class BL_PROCESO
    Inherits BL_BASE
    Private data As DA_PROCESO
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ADD(ByVal PROCESO As BE_PROCESO) As Integer
        Try
            Return data.ADD(PROCESO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT(ByVal PROCESO As BE_PROCESO) As Integer
        Try
            Return data.EDIT(PROCESO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para cambiar de estado al Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function EDIT_EST(ByVal PROCESO As BE_PROCESO) As Integer
        Try
            Return data.EDIT_EST(PROCESO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEL(ByVal PROCESO As BE_PROCESO) As Integer
        Try
            Return data.DEL(PROCESO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="PROCESO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal PROCESO As BE_PROCESO) As List(Of BE_PROCESO)
        Dim _RESULTADO As New List(Of BE_PROCESO)
        Dim cn As New OracleConnection(data.TX_CADENA_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = CType(data.ID(cn, PROCESO), OracleDataReader)
            While dr.Read
                Dim _ITEM As New BE_PROCESO
                _ITEM.ID_PROCESO = Dame_Entero(dr("ID_PROCESO"))
                _ITEM.TX_FECHA_PROCESO = Dame_Texto(dr("TX_FECHA_PROCESO"))
                _ITEM.TX_HORA_PROCESO = Dame_Texto(dr("TX_HORA_PROCESO"))
                _ITEM.TX_FECHA_ARCHIVO = Dame_Texto(dr("TX_FECHA_ARCHIVO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.QT_REGISTRO = Dame_Entero(dr("QT_REGISTRO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.SS_TOTAL = Dame_Decimal(dr("SS_TOTAL"))
                _ITEM.SS_TOTAL_CAL = Dame_Decimal(dr("SS_TOTAL_CAL"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCloseDR(cn, dr)
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="PROCESO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal PROCESO As BE_PROCESO) As BE_PROCESO
        Dim cn As New OracleConnection(data.TX_CADENA_CONEXION)
        Dim _ITEM As New BE_PROCESO
        Dim dr As OracleDataReader = Nothing
        Try
            dr = CType(data.ID(cn, PROCESO), OracleDataReader)
            If dr.Read Then
                _ITEM.FL_ENCONTRADO = True
                _ITEM.ID_PROCESO = Dame_Entero(dr("ID_PROCESO"))
                _ITEM.TX_FECHA_PROCESO = Dame_Texto(dr("TX_FECHA_PROCESO"))
                _ITEM.TX_HORA_PROCESO = Dame_Texto(dr("TX_HORA_PROCESO"))
                _ITEM.TX_FECHA_ARCHIVO = Dame_Texto(dr("TX_FECHA_ARCHIVO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.QT_REGISTRO = Dame_Entero(dr("QT_REGISTRO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.SS_TOTAL = Dame_Decimal(dr("SS_TOTAL"))
                _ITEM.SS_TOTAL_CAL = Dame_Decimal(dr("SS_TOTAL_CAL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCloseDR(cn, dr)
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="PROCESO">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	09/01/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_FECHA(ByVal PROCESO As BE_PROCESO) As BE_PROCESO
        Dim cn As New OracleConnection(data.TX_CADENA_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Dim _ITEM As BE_PROCESO = Nothing
        Try
            dr = data.LST_X_FECHA(cn, PROCESO)
            If dr.Read Then
                _ITEM = New BE_PROCESO
                _ITEM.ID_PROCESO = Dame_Entero(dr("ID_PROCESO"))
                _ITEM.TX_FECHA_PROCESO = Dame_Texto(dr("TX_FECHA_PROCESO"))
                _ITEM.TX_HORA_PROCESO = Dame_Texto(dr("TX_HORA_PROCESO"))
                _ITEM.TX_FECHA_ARCHIVO = Dame_Texto(dr("TX_FECHA_ARCHIVO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.QT_REGISTRO = Dame_Entero(dr("QT_REGISTRO"))
                _ITEM.QT_REGISTRO_CAL = Dame_Entero(dr("QT_REGISTRO_CAL"))
                _ITEM.SS_TOTAL = Dame_Decimal(dr("SS_TOTAL"))
                _ITEM.SS_TOTAL_CAL = Dame_Decimal(dr("SS_TOTAL_CAL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCloseDR(cn, dr)
        End Try
    End Function


    Public Sub New()
        data = New DA_PROCESO
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class