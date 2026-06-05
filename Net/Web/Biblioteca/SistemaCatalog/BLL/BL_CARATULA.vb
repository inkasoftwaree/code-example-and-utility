Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones, BE
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_CARATULA
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_CARATULA
    Inherits BL_BASE

    Private data As New DA.DA_CARATULA



    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID_BL(ByVal BE_CARATULA As BE_CARATULA) As BE_CARATULA
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Dim _ITEM As New BE_CARATULA
        Try
            dr = data.ID(cn, BE_CARATULA)
            If dr.Read Then
                _ITEM.FL_EXISTE = True
                _ITEM.BL_IMAGEN = CType(dr("BL_CARATULA"), Byte())
                _ITEM.TX_FORMATO = Dame_Texto(dr("TX_FORMATO"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)''' </summary>
    ''' <param name="BE_CARATULA">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	24/04/2009	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function ID(ByVal BE_CARATULA As BE_CARATULA) As BE_CARATULA
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Dim _ITEM As New BE_CARATULA
        Try
            BE_CARATULA.ID_EST_REG = 1
            dr = data.ID(cn, BE_CARATULA)
            If dr.Read Then
                _ITEM.FL_EXISTE = True
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_NOMBRE_ARCHIVO = Dame_Texto(dr("TX_NOMBRE_ARCHIVO"))
                _ITEM.TX_FORMATO = Dame_Texto(dr("TX_FORMATO"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA.DA_CARATULA
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class