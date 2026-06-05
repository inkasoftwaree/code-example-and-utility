Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, BE, BL
Imports UTILITARIO
Imports System.IO
Imports System.Text
Imports System.Collections.Generic
Partial Class wf_publicacion_preview
    Inherits PageBase
    'Private LTS_ANALITICO As List(Of BE.BE_ANALITICO)
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            pCargarPublicacion()
            pCargarAdquisiciones()
        Else
            'If hdnBANDERA.Value = "ELIMINAANALISISPUBLICACION" Then
            '    hdnBANDERA.Value = ""
            '    pEliminarAnalisisPublicacion()
            'Else
            If hdnBANDERA.Value = "ELIMINAPERIODICIDAD" Then
                hdnBANDERA.Value = ""
                pEliminarAdquisicion()
            ElseIf hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                pCargarAdquisiciones()
            End If
        End If
    End Sub
    Public Sub pCargarPublicacion()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BE_MATERIAL As New BE_MATERIAL
        Try
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            hdnID_TIPO_MATERIAL.Value = BE_MATERIAL.ID_TIPO_MATERIAL.ToString
            lblID.InnerText = "ID Publicación: " & BE_MATERIAL.ID_MATERIAL.ToString("00000")
            lblTitulo.InnerText = BE_MATERIAL.TX_TITULO_MATERIAL
            lblAparicion.InnerText = BE_MATERIAL.TX_PERIODICIDAD
            lblEditorial.InnerText = BE_MATERIAL.PUB_PERIODICA_TX_EDITOR
            lblISSN.InnerText = BE_MATERIAL.tx_issn
            lblLugar.InnerText = BE_MATERIAL.PIE_TX_CIUDAD
            lblDescriptores.InnerText = BE_MATERIAL.TX_DESCRIPTOR
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Sub

    Public Sub pCargarAdquisiciones()
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim ADQUISICION As New BE_ADQUISICION
        'Dim BL_ANALITICO As New BL_ANALITICO
        'Dim ANALITICO As New BE_ANALITICO
        Try
            'ANALITICO.ID_MATERIAL = Dame_Entero(Me.hdnID_MATERIAL.Value)
            'LTS_ANALITICO = BL_ANALITICO.LST_X_MATERIAL(ANALITICO)
            ADQUISICION.ID_MATERIAL = Dame_Entero(Me.hdnID_MATERIAL.Value)
            Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.LST(ADQUISICION)
            _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("TX_ANO DESC,NU_ADQUISICION DESC"))
            Pager1.bindDataWithPaging(rptADQUISICION, _RESULTADO)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            ADQUISICION.Dispose()
            ADQUISICION = Nothing
            'BL_ANALITICO.DISPOSE()
            'BL_ANALITICO = Nothing
            'ANALITICO.Dispose()
            'ANALITICO = Nothing
        End Try
    End Sub
  
    Private Sub pEliminarAdquisicion()
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim BE_ADQUISICION As New BE_ADQUISICION
        'Dim BL_ANALITICO As New BL_ANALITICO
        'Dim BE_ANALITICO As New BE_ANALITICO
        Try
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnCODIGO.Value)
            'BE_ANALITICO.ID_ADQUISICION = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_ADQUISICION.DEL(BE_ADQUISICION)
            'BL_ANALITICO.DEL_X_ADQUISICION(BE_ANALITICO)
            pCargarAdquisiciones()
            Msg("Se elimino la Adquisición")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
            'BL_ANALITICO.DISPOSE()
            'BL_ANALITICO = Nothing
            'BE_ANALITICO.Dispose()
            'BE_ANALITICO = Nothing
        End Try
    End Sub
    'Private Sub pEliminarAnalisisPublicacion()
    '    Dim BL_ANALITICO As New BL_ANALITICO
    '    Dim BE_ANALITICO As New BE_ANALITICO
    '    Try
    '        BE_ANALITICO.ID_ANALITICO = Dame_Entero(hdnCODIGO.Value)
    '        hdnCODIGO.Value = ""
    '        BL_ANALITICO.DEL(BE_ANALITICO)
    '        pCargarPeriodicidad()
    '    Catch ex As Exception
    '        ShowErrorMessage(ex)
    '    Finally
    '        BL_ANALITICO.Dispose()
    '        BL_ANALITICO = Nothing
    '        BE_ANALITICO.Dispose()
    '        BE_ANALITICO = Nothing
    '    End Try
    'End Sub


    'Public Function fCargarAnaliticos(ByVal ID_ADQUISICION As Integer) As List(Of BE_ANALITICO)
    '    Return LTS_ANALITICO.FindAll(Function(c As BE_ANALITICO) c.ID_ADQUISICION = ID_ADQUISICION)
    'End Function

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarAdquisiciones()
    End Sub
End Class