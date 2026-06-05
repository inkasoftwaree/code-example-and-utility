Option Strict On
Option Explicit On
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.Collections.Generic
Imports JNE.UTILITARIO.Funciones
Public Class BL_MATERIAL
    Inherits BL_BASE
    Private data As DA.DA_MATERIAL

    Public Function lst(ByVal BE_MATERIAL As BE.BE_MATERIAL) As List(Of BE.BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE.BE_MATERIAL)
        Dim CN As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.lst(CN, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE.BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("TX_SIGNATURA_MATERIAL"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
           pCerrarDR(CN, dr)
        End Try
    End Function


    Public Function ID(ByVal BE_MATERIAL As BE.BE_MATERIAL) As BE.BE_MATERIAL
        Dim _ITEM As New BE.BE_MATERIAL
        Dim cn As New OracleConnection(TX_CONEXION)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, BE_MATERIAL)
            If dr.Read Then
                _ITEM.ID_MATERIAL = Dame_Entero(dr("id_MATERI"))
                _ITEM.SIG_FG_COLECC = Dame_Texto(dr("SIG_FG_COLECC"))
                _ITEM.SIG_TX_CLASIFICACION = Dame_Texto(dr("SIG_TX_CLASIF"))
                _ITEM.SIG_TX_NOT_INT = Dame_Texto(dr("SIG_TX_NOT_INT"))
                _ITEM.SIG_TX_NUM_EDI = Dame_Texto(dr("SIG_TX_NUM_EDI"))
                _ITEM.SIG_TX_ANO = Dame_Texto(dr("SIG_TX_ANO"))
                _ITEM.SIG_TX_PREFIJO = Dame_Texto(dr("SIG_TX_PREFIJ"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("tx_titulo"))
                _ITEM.TX_EDICION = Dame_Texto(dr("tx_edicion"))
                _ITEM.DES_TX_PAG = Dame_Texto(dr("DES_TX_PAG"))
                _ITEM.DES_TX_TOMO = Dame_Texto(dr("DES_TX_TOMO"))
                _ITEM.DES_ID_TIPO_MEDIO = Dame_Entero(dr("DES_ID_TIP_MED"))
                _ITEM.PIE_TX_CIUDAD = Dame_Texto(dr("PIE_TX_CIUDAD"))
                _ITEM.PIE_ID_EDITORIAL = Dame_Entero(dr("pie_id_editorial"))
                _ITEM.TX_EDITORIAL = Dame_Texto(dr("TX_EDITORIAL"))
                _ITEM.PUB_PERIODICA_ID_EDITOR = Dame_Entero(dr("pub_periodica_id_editor"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.PIE_TX_ANO = Dame_Texto(dr("PIE_TX_ANO"))
                _ITEM.SER_TX_NOM_COL = Dame_Texto(dr("SER_TX_NOM_COL"))
                _ITEM.TX_NOT_GEN = Dame_Texto(dr("tx_not_gen"))
                _ITEM.SER_TX_SUBSER = Dame_Texto(dr("SER_TX_SUBSER"))
                _ITEM.tx_isbn = Dame_Texto(dr("tx_isbn"))
                _ITEM.tx_issn = Dame_Texto(dr("tx_issn"))
                _ITEM.TX_RESUMEN = Dame_Texto(dr("tx_resume"))
                _ITEM.ID_PERIODO = Dame_Entero(dr("ID_PERIOD"))
                _ITEM.FE_PUBLIC = Dame_Texto(dr("FE_PUBLIC"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("id_tip_mat"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("tx_autor_MATERIAL"))
                _ITEM.TX_IDIOMA = Dame_Texto(dr("tx_idioma"))
                _ITEM.TX_TIPO_MEDIO = Dame_Texto(dr("tx_tipo_medio"))
                _ITEM.TX_PERIODICIDAD = Dame_Texto(dr("tx_aparicion"))
                _ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("tx_signatura"))
                _ITEM.TX_FUENTE = Dame_Texto(dr("TX_FUENTE"))
                _ITEM.TX_URL_FUENTE = Dame_Texto(dr("TX_URL_FUENTE"))
                _ITEM.TX_SECCION = Dame_Texto(dr("TX_SECCION"))
                _ITEM.FE_PUBLICACION = Dame_Texto(dr("FE_PUBLICACION"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function


  
   

    Public Sub New()
        data = New DA.DA_MATERIAL
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class