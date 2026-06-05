Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones, JNE.DA.ACTIVE_DIRECTORY
Public Class BL_GRUPO
    Inherits BL_BASE
    Private data As DA_GRUPO
    Public Function ADD(ByVal GRUPO As BE_GRUPO) As Integer
        Try
            Return data.ADD(GRUPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal GRUPO As BE_GRUPO)
        Try
            data.EDIT(GRUPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub ALL_DEL(ByVal GRUPO As BE_GRUPO)
        Try
            data.ALL_DEL(GRUPO)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Function ID(ByVal GRUPO As BE_GRUPO) As BE_GRUPO
        Dim _ITEM As New BE_GRUPO
        _ITEM.FL_ENCONTRADO = False
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, GRUPO)
            If dr.Read Then
                _ITEM.FL_ENCONTRADO = True
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_NOMBRE_VISTA = Dame_Texto(dr("TX_NOMBRE_VISTA"))
                _ITEM.TX_RUTA_DOMINIO = Dame_Texto(dr("TX_RUTA_DOMINIO"))
                _ITEM.TX_DESCRIPCION = Dame_Texto(dr("TX_DESCRIPCION"))
                _ITEM.TX_NAT_GUID_GRUPO = Dame_Texto(dr("TX_NAT_GUID_GRUPO"))
                _ITEM.ID_GRUPO = Dame_Entero(dr("ID_GRUPO"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_GRUPO
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class