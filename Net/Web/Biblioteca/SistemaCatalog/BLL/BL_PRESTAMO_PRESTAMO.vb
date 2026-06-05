Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_PRESTAMO_DETALLE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_PRESTAMO_DETALLE
    Inherits BL_BASE
    Dim data As New DA.DA_PRESTAMO_DETALLE
    ''' ----------------------------------------------------------------------------- 
    ''' <summary>
    '''   Procedimiento de Negocio para Agregar un Nuevo Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function PRESTAMO_DETALLE_ADD(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Try
            Return data.PRESTAMO_DETALLE_ADD(Nothing, BE_PRESTAMO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    '''   Procedimiento de Negocio para Editar el Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function PRESTAMO_DETALLE_EDIT(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Try
            Return data.PRESTAMO_DETALLE_EDIT(Nothing, BE_PRESTAMO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ANULAR(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Try
            Return data.ANULAR(Nothing, BE_PRESTAMO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para eliminar un Registro
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ELIMINAR(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Try
            Return data.ELIMINAR(Nothing, BE_PRESTAMO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_PRESTAMO(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As List(Of BE.BE_PRESTAMO_DETALLE)
        Dim _RESULTADO As New List(Of BE.BE_PRESTAMO_DETALLE)
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.LST_X_PRESTAMO(cn, BE_PRESTAMO_DETALLE)
            While dr.Read
                Dim _ITEM As New BE.BE_PRESTAMO_DETALLE
                _ITEM.ID_PRESTAMO = Dame_Entero(dr("ID_PRESTAMO"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.FE_DEVOLUCION = Dame_Texto(dr("FE_DEVOLUCION"))
                _ITEM.FE_DEVOLUCION_EFECTIVA = Dame_Texto(dr("FE_DEVOLUCION_EFECTIVA"))
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.ID_ADQUISICION_PRESTADO = Dame_Entero(dr("ID_ADQUISICION_PRESTADO"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
           pCerrarDR(CN, dr)
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	15/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function DEVOLVER(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As Integer
        Try
            Return data.DEVOLVER(BE_PRESTAMO_DETALLE)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_PRESTAMO_DETALLE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_PRESTAMO_DETALLE As BE.BE_PRESTAMO_DETALLE) As BE.BE_PRESTAMO_DETALLE
        Dim _ITEM As New BE.BE_PRESTAMO_DETALLE
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, BE_PRESTAMO_DETALLE)
            If dr.Read Then
                _ITEM.ID_PRESTAMO = Dame_Entero(dr("ID_PRESTAMO"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.FE_DEVOLUCION = Dame_Texto(dr("FE_DEVOLUCION"))
                _ITEM.FE_DEVOLUCION_EFECTIVA = Dame_Texto(dr("FE_DEVOLUCION_EFECTIVA"))
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _ITEM.ID_ADQUISICION_PRESTADO = Dame_Entero(dr("ID_ADQUISICION_PRESTADO"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
           pCerrarDR(CN, dr)
        End Try
    End Function


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar todos lo registros
    ''' </summary>
    ''' <param name="BE_PRESTAMO"></param>
    ''' <returns></returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	16/05/2011	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST(ByVal BE_PRESTAMO As BE.BE_PRESTAMO) As String
        Dim sb As New System.Text.StringBuilder("")
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.LST(cn, BE_PRESTAMO)
            While dr.Read
                sb.Append("<tr>")
                sb.Append("<td>" & Dame_Texto(dr("TX_SIGNATURA_BUSQUEDA")) & "</td>")
                sb.Append("<td>" & Dame_Texto(dr("NU_ADQUISICION")) & "</td>")
                sb.Append("<td>" & Fecha(dr("FE_ADQUIS")) & "</td>")
                sb.Append("<td>" & Dame_Texto(dr("TX_PERIODO")) & "</td>")
                sb.Append("<td>" & Dame_Texto(dr("TX_ANO")) & "</td>")
                sb.Append("<td>" & If(Dame_Entero(dr("ID_TIPO_MATERIAL")) = 1, "MATERIAL MONOGRAFICO", "PUBLICACION PERIODICA") & "</td>")
                sb.Append("<td>" & Fecha(dr("FE_PRESTAMO")) & "</td>")
                sb.Append("<td>" & Fecha(dr("FE_DEVOLUCION")) & "</td>")
                sb.Append("<td>" & Fecha(dr("FE_DEVOLUCION_EFECTIVA")) & "</td>")
                sb.Append("<td>" & Dame_Texto(dr("TX_NOMBRE")) & " " & Dame_Texto(dr("TX_APELLIDO_P")) & " " & Dame_Texto(dr("TX_APELLIDO_M")) & "</td>")
                sb.Append("<td>" & If(Dame_Entero(dr("ID_EST_REG")) = 0, "ANULADO", "ACTIVO") & "</td>")
                sb.Append("</tr>")
            End While
            Return sb.ToString
        Catch ex As Exception
            Throw ex
        Finally
           pCerrarDR(CN, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA.DA_PRESTAMO_DETALLE
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class