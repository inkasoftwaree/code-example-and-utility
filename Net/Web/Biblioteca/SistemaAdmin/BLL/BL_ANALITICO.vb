Option Strict On
Option Explicit On
Imports System.Data.SqlClient
Imports System.Data.SqlTypes
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, DA, BE
Public Class BL_ANALITICO
    Inherits BL_BASE
    Private DATA As DA_ANALITICO
    Public Function ADD(ByVal ANALITICO As BE_ANALITICO) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_ANALITICO As New DA_ANALITICO
        Dim DA_ANALITICO_AUTOR As New DA_ANALITICO_AUTOR
        Dim DA_ANALITICO_DESCRIPTOR As New DA_ANALITICO_DESCRIPTOR

        Dim I As Integer
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            ANALITICO.ID_ANALITICO = ID_ANALITICO(TRANSACCION).ID_ANALITICO 'CODIGO DEL ANALITICO
            DA_ANALITICO.ADD(TRANSACCION, ANALITICO)

            For I = 0 To ANALITICO.ANALITICO_AUTOR.Count - 1
                Dim ANALITICO_AUTOR As BE_ANALITICO_AUTOR = ANALITICO.ANALITICO_AUTOR.Item(I)
                ANALITICO_AUTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
                DA_ANALITICO_AUTOR.ADD(TRANSACCION, ANALITICO_AUTOR)
                ANALITICO_AUTOR = Nothing
            Next I

            For I = 0 To ANALITICO.ANALITICO_DESCRIPTOR.Count - 1
                Dim ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR = ANALITICO.ANALITICO_DESCRIPTOR.Item(I)
                ANALITICO_DESCRIPTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
                DA_ANALITICO_DESCRIPTOR.ADD(TRANSACCION, ANALITICO_DESCRIPTOR)
                ANALITICO_DESCRIPTOR = Nothing
            Next I

            TRANSACCION.Commit()
            Return ANALITICO.ID_ANALITICO
        Catch EX As Exception
            TRANSACCION.Rollback()
            Throw EX
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_ANALITICO.Dispose()
            DA_ANALITICO = Nothing
            DA_ANALITICO_AUTOR.Dispose()
            DA_ANALITICO_AUTOR = Nothing
            DA_ANALITICO_DESCRIPTOR.Dispose()
            DA_ANALITICO_DESCRIPTOR = Nothing
        End Try
    End Function

    Public Function EDIT(ByVal ANALITICO As BE_ANALITICO) As Integer
        Dim CONEXION As SqlConnection = New SqlConnection(TX_CONEXION)
        Dim TRANSACCION As SqlTransaction = Nothing
        Dim DA_ANALITICO As New DA_ANALITICO
        Dim DA_ANALITICO_AUTOR As New DA_ANALITICO_AUTOR
        Dim DA_ANALITICO_DESCRIPTOR As New DA_ANALITICO_DESCRIPTOR
        Dim BE_ANALITICO_AUTOR As New BE_ANALITICO_AUTOR
        Dim I As Integer
        Dim BE_ANALITICO_DESCRIPTOR As New BE_ANALITICO_DESCRIPTOR
        Try
            CONEXION.Open()
            TRANSACCION = CONEXION.BeginTransaction()
            DA_ANALITICO.EDIT(TRANSACCION, ANALITICO)
            BE_ANALITICO_AUTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
            DA_ANALITICO_AUTOR.DEL(TRANSACCION, BE_ANALITICO_AUTOR)
            For I = 0 To ANALITICO.ANALITICO_AUTOR.Count - 1
                Dim ANALITICO_AUTOR As BE_ANALITICO_AUTOR = ANALITICO.ANALITICO_AUTOR.Item(I)
                ANALITICO_AUTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
                DA_ANALITICO_AUTOR.ADD(TRANSACCION, ANALITICO_AUTOR)
                ANALITICO_AUTOR = Nothing
            Next I
            BE_ANALITICO_DESCRIPTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
            DA_ANALITICO_DESCRIPTOR.DEL(TRANSACCION, BE_ANALITICO_DESCRIPTOR)
            For I = 0 To ANALITICO.ANALITICO_DESCRIPTOR.Count - 1
                Dim ANALITICO_DESCRIPTOR As BE_ANALITICO_DESCRIPTOR = ANALITICO.ANALITICO_DESCRIPTOR.Item(I)
                ANALITICO_DESCRIPTOR.ID_ANALITICO = ANALITICO.ID_ANALITICO
                DA_ANALITICO_DESCRIPTOR.ADD(TRANSACCION, ANALITICO_DESCRIPTOR)
                ANALITICO_DESCRIPTOR = Nothing
            Next I
            TRANSACCION.Commit()
            Return ANALITICO.ID_ANALITICO
        Catch EX As Exception
            TRANSACCION.Rollback()
            Throw EX
        Finally
            CONEXION.Close()
            CONEXION.Dispose()
            CONEXION = Nothing
            TRANSACCION.Dispose()
            TRANSACCION = Nothing
            DA_ANALITICO.Dispose()
            DA_ANALITICO = Nothing
            DA_ANALITICO_AUTOR.Dispose()
            DA_ANALITICO_AUTOR = Nothing
            DA_ANALITICO_DESCRIPTOR.Dispose()
            DA_ANALITICO_DESCRIPTOR = Nothing
        End Try
    End Function

    Public Function DEL(ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Try
            Return DATA.DEL(Nothing, BE_ANALITICO)
        Catch EX As Exception
            Throw EX
        End Try
    End Function

    Public Function LST(ByVal BE_ANALITICO As BE_ANALITICO) As List(Of BE_ANALITICO)
        Dim _RESULTADO As New List(Of BE_ANALITICO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim DR As SqlDataReader = Nothing
        Try
            DR = DATA.LST(CN, BE_ANALITICO)
            While DR.Read
                Dim _ITEM As New BE_ANALITICO
                _ITEM.FE_CRE = Dame_Texto(DR("FE_CRE"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERIAL"))
                _ITEM.ID_ANALITICO = Dame_Entero(DR("ID_ANALITICO"))
                _ITEM.ID_ADQUISICION = Dame_Entero(DR("ID_ADQUISICION"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(DR("ID_TIPO_MATERIAL"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(DR("TX_TITULO_MATERIAL"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(DR("TX_SIGNATURA"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(DR("TX_TITULO_ANALITICO"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(DR("TX_TIPO_MATERIAL"))
                _ITEM.TX_TIPO_ANALITICO = Dame_Texto(DR("TX_TIPO_ANALITICO"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(DR("TX_AUTOR_MATERIAL"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(DR("TX_AUTOR_ANALITICO"))
                _ITEM.ID_EST_REG = Dame_Entero(DR("ID_EST_REG"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch EX As Exception
            Throw EX
        Finally
            pCerrarDR(CN, DR)
        End Try
    End Function

    Public Function ID(ByVal BE_ANALITICO As BE_ANALITICO) As BE_ANALITICO
        Dim _ITEM As New BE_ANALITICO
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim DR As SqlDataReader = Nothing
        Try
            DR = DATA.ID(CN, BE_ANALITICO)
            If DR.Read Then
                _ITEM.ID_ANALITICO = Dame_Entero(DR("ID_ANALIT"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERI"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(DR("TX_TITULO_ANALITICO"))
                _ITEM.TX_TITULO_MATERIAL = Dame_Texto(DR("TX_TITULO_MATERIAL"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(DR("NU_PAG_INI"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(DR("NU_PAG_FIN"))
                _ITEM.TX_RESUMEN = Dame_Texto(DR("TX_RESUME"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(DR("TX_DESCRIPTOR"))
                _ITEM.ID_ADQUISICION = Dame_Entero(DR("ID_ADQUIS"))
                _ITEM.TX_AUTOR_MATERIAL = Dame_Texto(DR("TX_AUTOR_MATERIAL"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(DR("TX_AUTOR_ANALITICO"))
                _ITEM.TX_TIPO_MATERIAL = Dame_Texto(DR("TX_TIPO_ANALITICO"))
                _ITEM.TX_SIGNATURA_BUSQUEDA = Dame_Texto(DR("TX_SIGNATURA"))
                _ITEM.ADQUISICION.TX_VOLUMEN = Dame_Texto(DR("TX_VOLUME"))
                _ITEM.ADQUISICION.TX_ANO = Dame_Texto(DR("TX_ANO"))
                _ITEM.ADQUISICION.TX_PERIODO = Dame_Texto(DR("TX_PERIOD"))
                _ITEM.MATERIAL.TX_PERIODICIDAD = Dame_Texto(DR("TX_PERIODICIDAD"))
                _ITEM.MATERIAL.PIE_TX_CIUDAD = Dame_Texto(DR("PIE_TX_CIUDAD"))
                _ITEM.MATERIAL.PUB_PERIODICA_TX_EDITOR = Dame_Texto(DR("PUB_PERIODICA_TX_EDITOR"))
                _ITEM.MATERIAL.TX_ISSN = Dame_Texto(DR("TX_ISSN"))
            End If
            Return _ITEM
        Catch EX As Exception
            Throw EX
        Finally
            pCerrarDR(CN, DR)
        End Try
    End Function
    Public Function EDIT_EST(ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Try
            DATA.EDIT_EST(Nothing, BE_ANALITICO)
        Catch EX As Exception
            Throw EX
        End Try
    End Function
    Public Function LST_X_MATERIAL(ByVal BE_ANALITICO As BE_ANALITICO) As List(Of BE_ANALITICO)
        Dim _RESULTADO As New List(Of BE_ANALITICO)
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim DR As SqlDataReader = Nothing
        Try
            DR = DATA.LST_X_MATERIAL(CN, BE_ANALITICO)
            While DR.Read
                Dim _ITEM As New BE_ANALITICO
                _ITEM.ID_ANALITICO = Dame_Entero(DR("ID_ANALIT"))
                _ITEM.ID_TIPO_MATERIAL = Dame_Entero(DR("ID_TIP_ANA"))
                _ITEM.TX_TITULO_ANALITICO = Dame_Texto(DR("TX_TITULO"))
                _ITEM.NU_PAGINA_INI = Dame_Entero(DR("NU_PAG_INI"))
                _ITEM.NU_PAGINA_FIN = Dame_Entero(DR("NU_PAG_FIN"))
                _ITEM.TX_RESUMEN = Dame_Texto(DR("TX_RESUME"))
                _ITEM.TX_DESCRIPTOR = Dame_Texto(DR("TX_DESCRI"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERI"))
                _ITEM.TX_AUTOR_ANALITICO = Dame_Texto(DR("TX_AUTOR_ANALITICO"))
                _ITEM.ID_ADQUISICION = Dame_Entero(DR("ID_ADQUIS"))
                _ITEM.TX_TIPO_ANALITICO = Dame_Texto(DR("TX_TIPO_ANALITICO"))
                _ITEM.ID_MATERIAL = Dame_Entero(DR("ID_MATERI"))
                _ITEM.ID_ADQUISICION = Dame_Entero(DR("ID_ADQUIS"))
                _RESULTADO.Add(_ITEM)
            End While
            Return _RESULTADO
        Catch EX As Exception
            Throw EX
        Finally
            pCerrarDR(CN, DR)
        End Try
    End Function

    Public Function DEL_X_ADQUISICION(ByVal BE_ANALITICO As BE_ANALITICO) As Integer
        Try
            Return DATA.DEL_X_ADQUISICION(Nothing, BE_ANALITICO)
        Catch EX As EXCEPTION
            Throw EX
        End Try
    End Function
    Public Function ID_ANALITICO(ByVal tr As SqlTransaction) As BE_ANALITICO
        Dim _ITEM As New BE_ANALITICO
        Dim CN As New SqlConnection(TX_CONEXION)
        Dim dr As SqlDataReader = Nothing
        Try
            dr = DATA.ID_ANALITICO(tr)
            If dr.Read Then
                _ITEM.ID_ANALITICO = Dame_Entero(dr("ID_ANALITICO"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function
    Public Sub New()
        DATA = New DA_ANALITICO
    End Sub

    Public Overloads Sub DISPOSE()
        DATA.DISPOSE()
        DATA = Nothing
        MyBase.FINALIZE()
        MyBase.DISPOSE()
    End Sub
End Class
