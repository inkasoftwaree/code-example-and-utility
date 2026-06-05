Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones, BE, DA
Public Class BL_ANALITICO
    Inherits BL_BASE
    Private data As DA_ANALITICO
    Public Function lst(ByVal BE_ANALITICO As BE_ANALITICO) As List(Of BE_ANALITICO)
        Dim _RESULTADO As New List(Of BE.BE_ANALITICO)
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.LST(cn, BE_ANALITICO)
            While dr.Read
                Dim _ITEM As New BE.BE_ANALITICO
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_ANALITICO = Dame_Entero(dr("ID_ANALITICO"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("TX_SIGNATURA_MATERIAL"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(dr("TX_TITULO_ANALITICO"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(dr("TX_AUTOR_ANALITICO"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR_ANALITICO"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Function ID(ByVal BE_ANALITICO As BE_ANALITICO) As BE.BE_ANALITICO
        Dim _ITEM As New BE_ANALITICO
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, BE_ANALITICO)
            If dr.Read Then
                _ITEM.ID_ANALITICO = Dame_Entero(dr("ID_ANALIT"))
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERI"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(dr("TX_TITULO_ANALITICO"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(dr("nu_pag_ini"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(dr("nu_pag_fin"))
                _ITEM.TX_RESUMEN = Dame_Texto(dr("tx_resume"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUIS"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("tx_autor_material"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(dr("tx_autor_analitico"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("tx_tipo_analitico"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("tx_signatura"))
                _ITEM.ADQUISICION.TX_VOLUMEN = Dame_Texto(dr("tx_volume"))
                _ITEM.ADQUISICION.TX_ANO = Dame_Texto(dr("tx_ano"))
                _ITEM.ADQUISICION.TX_PERIODO = Dame_Texto(dr("tx_period"))
                _ITEM.MATERIAL.TX_PERIODICIDAD = Dame_Texto(dr("tx_periodicidad"))
                _ITEM.MATERIAL.PIE_TX_CIUDAD = Dame_Texto(dr("PIE_TX_CIUDAD"))
                _ITEM.MATERIAL.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("pub_periodica_tx_editor"))
                _ITEM.MATERIAL.TX_ISSN = Dame_Texto(dr("tx_issn"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function


    Public Sub New()
        data = New DA_ANALITICO
    End Sub

    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class