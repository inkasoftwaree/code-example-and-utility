Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
''' -----------------------------------------------------------------------------
''' Project	 : BL
''' Class	 : BL_CLIENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
'''
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
''' </history>
''' -----------------------------------------------------------------------------
Public Class BL_CLIENTE
    Inherits BL_BASE
    Dim data As New DA.DA_CLIENTE
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento de Negocio para listar un registro por su Codigo Unico (Primary Key)
    ''' </summary>
    ''' <param name="BE_CLIENTE">Parametros con los criterios de busqueda</param>
    ''' <returns>Retorna un registro (DataReader)</returns>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	07/04/2010	Created
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Function LST_X_USUARIO(ByVal BE_CLIENTE As BE.BE_CLIENTE) As BE.BE_CLIENTE
        Dim _ITEM As New BE.BE_CLIENTE
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.LST_X_USUARIO(cn, BE_CLIENTE)
            If dr.Read Then
                _ITEM.FL_ENCONTRADO = True
                _ITEM.ID_CLIENTE = Dame_Entero(dr("ID_CLIENTE"))
                _ITEM.ID_TIPO_CLIENTE = Dame_Entero(dr("ID_TIPO_CLIENTE"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_APELLIDO_P = Dame_Texto(dr("TX_APELLIDO_P"))
                _ITEM.TX_APELLIDO_M = Dame_Texto(dr("TX_APELLIDO_M"))
                _ITEM.FE_NACIMIENTO = Dame_Texto(dr("FE_NACIMIENTO"))
                _ITEM.TX_EMAIL = Dame_Texto(dr("TX_EMAIL"))
                _ITEM.TX_TELEFONO_PERSONAL = Dame_Texto(dr("TX_TELEFONO_PERSONAL"))
                _ITEM.TX_MOVIL_PERSONAL = Dame_Texto(dr("TX_MOVIL_PERSONAL"))
                _ITEM.TX_DIRECCION = Dame_Texto(dr("TX_DIRECCION"))
                _ITEM.ID_IDENTIDAD = Dame_Texto(dr("ID_IDENTIDAD"))
                _ITEM.TX_USUARIO = Dame_Texto(dr("TX_USUARIO"))
                _ITEM.ID_AREA = Dame_Entero(dr("ID_AREA"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA.DA_CLIENTE
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class
