Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, BE, DA
Public Class BL_MATERIAL
    Inherits BL_BASE
    Private data As DA_MATERIAL
    Public Function ADD(ByVal MATERIAL As BE_MATERIAL) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_MATERIAL As New DA_MATERIAL
        Dim DA_MATERIAL_AUTOR As New DA_MATERIAL_AUTOR
        Dim DA_MATERIAL_IDIOMA As New DA_MATERIAL_IDIOMA
        Dim DA_MATERIAL_DESCRIPTOR As New DA_MATERIAL_DESCRIPTOR
        Dim I As Integer
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            MATERIAL.ID_MATERIAL = ID_MATERIAL(TRANSACCION).ID_MATERIAL  'codigo del material
            DA_MATERIAL.ADD(TRANSACCION, MATERIAL)
      
            For I = 0 To MATERIAL.MATERIAL_AUTOR.Count - 1
                Dim MATERIAL_AUTOR As BE_MATERIAL_AUTOR = MATERIAL.MATERIAL_AUTOR.Item(I)
                MATERIAL_AUTOR.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_AUTOR.ADD(TRANSACCION, MATERIAL_AUTOR)
                MATERIAL_AUTOR = Nothing
            Next I

            For I = 0 To MATERIAL.MATERIAL_IDIOMA.Count - 1
                Dim MATERIAL_IDIOMA As BE_MATERIAL_IDIOMA = MATERIAL.MATERIAL_IDIOMA.Item(I)
                MATERIAL_IDIOMA.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_IDIOMA.ADD(TRANSACCION, MATERIAL_IDIOMA)
                MATERIAL_IDIOMA = Nothing
            Next I

            For I = 0 To MATERIAL.MATERIAL_DESCRIPTOR.Count - 1
                Dim MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR = MATERIAL.MATERIAL_DESCRIPTOR.Item(I)
                MATERIAL_DESCRIPTOR.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_DESCRIPTOR.ADD(TRANSACCION, MATERIAL_DESCRIPTOR)
                MATERIAL_DESCRIPTOR = Nothing
            Next I

            TRANSACCION.Commit()
            Return MATERIAL.ID_MATERIAL
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_MATERIAL.Dispose()
            DA_MATERIAL = Nothing

            DA_MATERIAL_IDIOMA.Dispose()
            DA_MATERIAL_IDIOMA = Nothing
            DA_MATERIAL_AUTOR.Dispose()
            DA_MATERIAL_AUTOR = Nothing

            DA_MATERIAL_DESCRIPTOR.Dispose()
            DA_MATERIAL_DESCRIPTOR = Nothing

        End Try
    End Function

    Public Function EDIT(ByVal MATERIAL As BE_MATERIAL) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing

        'Dim PARAMETRO As New  BE_PARAMETRO

        Dim DA_MATERIAL As New DA_MATERIAL
        Dim DA_MATERIAL_AUTOR As New DA_MATERIAL_AUTOR
        Dim DA_MATERIAL_IDIOMA As New DA_MATERIAL_IDIOMA
        Dim DA_MATERIAL_DESCRIPTOR As New DA_MATERIAL_DESCRIPTOR
        Dim I As Integer
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            DA_MATERIAL.EDIT(TRANSACCION, MATERIAL)
            DA_MATERIAL_AUTOR.DEL(TRANSACCION, MATERIAL)
            For I = 0 To MATERIAL.MATERIAL_AUTOR.Count - 1
                Dim MATERIAL_AUTOR As BE_MATERIAL_AUTOR = MATERIAL.MATERIAL_AUTOR.Item(I)
                MATERIAL_AUTOR.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_AUTOR.ADD(TRANSACCION, MATERIAL_AUTOR)
                MATERIAL_AUTOR = Nothing
            Next I

            DA_MATERIAL_IDIOMA.DEL(TRANSACCION, MATERIAL)
            For I = 0 To MATERIAL.MATERIAL_IDIOMA.Count - 1
                Dim MATERIAL_IDIOMA As BE_MATERIAL_IDIOMA = MATERIAL.MATERIAL_IDIOMA.Item(I)
                MATERIAL_IDIOMA.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_IDIOMA.ADD(TRANSACCION, MATERIAL_IDIOMA)
                MATERIAL_IDIOMA = Nothing
            Next I

            DA_MATERIAL_DESCRIPTOR.DEL(TRANSACCION, MATERIAL)
            For I = 0 To MATERIAL.MATERIAL_DESCRIPTOR.Count - 1
                Dim MATERIAL_DESCRIPTOR As BE_MATERIAL_DESCRIPTOR = MATERIAL.MATERIAL_DESCRIPTOR.Item(I)
                MATERIAL_DESCRIPTOR.ID_MATERIAL = MATERIAL.ID_MATERIAL
                DA_MATERIAL_DESCRIPTOR.ADD(TRANSACCION, MATERIAL_DESCRIPTOR)
                MATERIAL_DESCRIPTOR = Nothing
            Next I

            TRANSACCION.Commit()
            Return MATERIAL.ID_MATERIAL
        Catch ex As Exception
            TRANSACCION.Rollback()
            Throw ex
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_MATERIAL.Dispose()
            DA_MATERIAL = Nothing
            DA_MATERIAL_IDIOMA.Dispose()
            DA_MATERIAL_IDIOMA = Nothing
            DA_MATERIAL_AUTOR.Dispose()
            DA_MATERIAL_AUTOR = Nothing
            DA_MATERIAL_DESCRIPTOR.Dispose()
            DA_MATERIAL_DESCRIPTOR = Nothing

        End Try
    End Function

    Public Function DEL(ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Try
            Return data.DEL(Nothing, BE_MATERIAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST(ByVal BE_MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST(CN, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.FE_CRE = Dame_Texto(dr("FE_CRE"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(dr("TX_SIGNATURA_BUSQUEDA"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.ID_EST_REG = Dame_Entero(dr("ID_EST_REG"))
                _ITEM.QT_ADQUISICIONES = Dame_Entero(dr("QT_ADQUISICIONES"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function


    Public Function ID(ByVal BE_MATERIAL As BE_MATERIAL) As BE_MATERIAL
        Dim _ITEM As New BE_MATERIAL
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID(cn, BE_MATERIAL)
            If dr.Read Then
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.SIG_FG_COLECCION = Dame_Texto(dr("SIG_FG_COLECCION"))
                _ITEM.SIG_TX_CLASIFICACION = Dame_Texto(dr("SIG_TX_CLASIFICACION"))
                _ITEM.SIG_TX_NOTACION_INTERNA = Dame_Texto(dr("SIG_TX_NOTACION_INTERNA"))
                _ITEM.SIG_TX_NUM_EDICION = Dame_Texto(dr("SIG_TX_NUM_EDICION"))
                _ITEM.SIG_TX_ANO = Dame_Texto(dr("SIG_TX_ANO"))
                _ITEM.SIG_TX_PREFIJO = Dame_Texto(dr("SIG_TX_PREFIJO"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("tx_titulo"))
                _ITEM.TX_EDICION = Dame_Texto(dr("tx_edicion"))
                _ITEM.DES_TX_PAGINA = Dame_Texto(dr("DES_TX_PAGINA"))
                _ITEM.DES_TX_TOMO = Dame_Texto(dr("DES_TX_TOMO"))
                _ITEM.DES_ID_TIPO_MEDIO = Dame_Entero(dr("DES_ID_TIPO_MEDIO"))
                _ITEM.PIE_TX_CIUDAD = Dame_Texto(dr("PIE_TX_CIUDAD"))
                _ITEM.PIE_ID_EDITORIAL = Dame_Entero(dr("pie_id_editorial"))
                _ITEM.TX_EDITORIAL = Dame_Texto(dr("TX_EDITORIAL"))
                _ITEM.PUB_PERIODICA_ID_EDITOR = Dame_Entero(dr("pub_periodica_id_editor"))
                _ITEM.PUB_PERIODICA_TX_EDITOR = Dame_Texto(dr("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.PIE_TX_ANO = Dame_Texto(dr("PIE_TX_ANO"))
                _ITEM.SER_TX_NOM_COLECCION = Dame_Texto(dr("SER_TX_NOM_COLECCION"))
                _ITEM.TX_NOTACION_GENERAL = Dame_Texto(dr("TX_NOTACION_GENERAL"))
                _ITEM.SER_TX_SUBSERIE = Dame_Texto(dr("SER_TX_SUBSERIE"))
                _ITEM.TX_ISBN = Dame_Texto(dr("TX_ISBN"))
                _ITEM.TX_ISSN = Dame_Texto(dr("TX_ISSN"))
                _ITEM.TX_RESUMEN = Dame_Texto(dr("TX_RESUMEN"))
                _ITEM.ID_PERIODICIDAD = Dame_Entero(dr("ID_PERIODICIDAD"))
                _ITEM.FE_PUBLICACION = Dame_Texto(dr("FE_PUBLICACION"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("tx_autor_MATERIAL"))
                _ITEM.TX_IDIOMA = Dame_Texto(dr("TX_IDIOMA"))

                _ITEM.TX_TIPO_MEDIO = Dame_Texto(dr("tx_tipo_medio"))
                _ITEM.TX_PERIODICIDAD = Dame_Texto(dr("tx_aparicion"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(dr("tx_signatura"))
                _ITEM.ID_FUENTE = Dame_Entero(dr("ID_FUENTE"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.ID_SECCION = Dame_Entero(dr("ID_SECCION"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.NU_PAGINA_INICIAL = Dame_Entero(dr("NU_PAGINA_INICIAL"))
                _ITEM.NU_PAGINA_FINAL = Dame_Entero(dr("NU_PAGINA_FINAL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function

    Public Function EDIT_EST(ByVal BE_MATERIAL As BE_MATERIAL) As Integer
        Try
            Return data.EDIT_EST(BE_MATERIAL)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function LST_ACTIVOS(ByVal BE_MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS(CN, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(dr("TX_SIGNATURA_BUSQUEDA"))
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

    Public Function LST_ACTIVOS_ADQUISICIONES(ByVal BE_MATERIAL As BE_MATERIAL) As List(Of BE_MATERIAL)
        Dim _RESULTADO As New List(Of BE_MATERIAL)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.LST_ACTIVOS_ADQUISICIONES(CN, BE_MATERIAL)
            While dr.Read
                Dim _ITEM As New BE_MATERIAL
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(dr("TX_SIGNATURA_BUSQUEDA"))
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

    Public Function LST_X_ADQUISICION(ByVal MATERIAL As BE_MATERIAL) As BE_MATERIAL
        Dim cn As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Dim _ITEM As New BE_MATERIAL
        Try
            dr = data.LST_X_ADQUISICION(cn, MATERIAL)
            If dr.Read Then
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                _ITEM.SIG_FG_COLECCION = Dame_Texto(dr("SIG_FG_COLECCION"))
                _ITEM.SIG_TX_CLASIFICACION = Dame_Texto(dr("SIG_TX_CLASIFICACION"))
                _ITEM.SIG_TX_NOTACION_INTERNA = Dame_Texto(dr("SIG_TX_NOTACION_INTERNA"))
                _ITEM.SIG_TX_NUM_EDICION = Dame_Texto(dr("SIG_TX_NUM_EDICION"))
                _ITEM.SIG_TX_ANO = Dame_Texto(dr("SIG_TX_ANO"))
                _ITEM.SIG_TX_PREFIJO = Dame_Texto(dr("SIG_TX_PREFIJO"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                _ITEM.TX_TIPO_MEDIO = Dame_Texto(dr("TX_TIPO_MEDIO"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("tx_titulo"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("tx_autor_material"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                _ITEM.ID_ADQUISICION = Dame_Entero(dr("ID_ADQUISICION"))
                _ITEM.NU_ADQUISICION = Dame_Entero(dr("NU_ADQUISICION"))
                _ITEM.TX_VOLUMEN = Dame_Texto(dr("TX_VOLUMEN"))
                _ITEM.TX_PERIODO = Dame_Texto(dr("TX_PERIODO"))
                _ITEM.TX_ANO = Dame_Texto(dr("TX_ANO"))
                _ITEM.TX_UBICACION = Dame_Texto(dr("TX_UBICACION"))
                _ITEM.FE_ADQUISICION = Dame_Texto(dr("FE_ADQUISICION"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(cn, dr)
        End Try
    End Function
    Public Function ID_MATERIAL(ByVal tr As SqlTransaction) As BE_MATERIAL
        Dim _ITEM As New BE_MATERIAL
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = data.ID_MATERIAL(tr)
            If dr.Read Then
                _ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function
    Public Sub New()
        data = New DA_MATERIAL
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class