Option Strict On
Option Explicit On 
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.DA.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones
Public Class BL_UNIDAD_ORGANIZACIONAL
    Inherits BL_BASE
    Private data As DA_UNIDAD_ORGANIZACIONAL
    Public Function ADD(ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As Integer
        Try
            Return data.ADD(UNI_ORGANIZACIONAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal UNIDAD_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Try
            data.EDIT(UNIDAD_ORGANIZACIONAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub ALL_DEL(ByVal UNIDAD_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Try
            data.ALL_DEL(UNIDAD_ORGANIZACIONAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub SIGLA_EDIT(ByVal cn As Object, ByVal UNI_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL)
        Try
            data.SIGLA_EDIT(cn, UNI_ORGANIZACIONAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub


    Public Function ID(ByVal UNIDAD_ORGANIZACIONAL As BE_UNI_ORGANIZACIONAL) As BE_UNI_ORGANIZACIONAL
        Dim _ITEM As New BE_UNI_ORGANIZACIONAL
        Dim cn As New OracleConnection(data.TX_ESQUEMA)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, UNIDAD_ORGANIZACIONAL)
            _ITEM.FL_ENCONTRADO = False
            If dr.Read Then
                _ITEM.FL_ENCONTRADO = True
                _ITEM.ID_NIVEL = Dame_Entero(dr("ID_NIVEL"))
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_NAT_GUID_UNI_ORGANIZACIONAL = Dame_Texto(dr("TX_NAT_GUID_UNI_ORGANIZACIONAL"))
                _ITEM.TX_RUTA_DOMINIO = Dame_Texto(dr("TX_RUTA_DOMINIO"))
                _ITEM.TX_DESCRIPCION = Dame_Texto(dr("TX_DESCRIPCION"))
                _ITEM.TX_NAT_GUID_PADRE = Dame_Texto(dr("TX_NAT_GUID_PADRE"))
                _ITEM.TX_SIGLA = Dame_Texto(dr("TX_SIGLA"))
                _ITEM.ID_UNI_ORGANIZACIONAL = Dame_Entero(dr("ID_UNI_ORGANIZACIONAL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function

    Public Sub New()
        data = New DA_UNIDAD_ORGANIZACIONAL
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class