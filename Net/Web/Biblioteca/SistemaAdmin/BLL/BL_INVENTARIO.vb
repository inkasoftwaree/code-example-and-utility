Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_INVENTARIO
    Inherits BL_BASE
    Private DATA As DA.DA_INVENTARIO
    Public Function LST(ByVal MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim DR As SqlDataReader = Nothing
        Try
            DR = DATA.LST(CN, MATERIAL)
            While DR.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.FE_CRE = Dame_Texto(DR("FE_CRE"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(DR("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(DR("TX_TITULO_MATERIAL"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(DR("TX_DESCRIPTOR"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(DR("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(DR("TX_TIPO_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(DR("TX_AUTOR_MATERIAL"))
                _ITEM.ID_EST_REG = Dame_Entero(DR("ID_EST_REG"))
                _ITEM.QT_ADQUISICIONES = Dame_Entero(DR("QT_ADQUISICIONES"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch EX As Exception
            Throw EX
        Finally
            pCerrarDR(CN, DR)
        End Try
    End Function

    Public Sub New()
        DATA = New DA_INVENTARIO
    End Sub

    Public Overloads Sub DISPOSE()
        DATA.Dispose()
        DATA = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class
