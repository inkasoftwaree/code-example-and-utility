Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports UTILITARIO.Funciones
Imports UTILITARIO
Partial Class wf_adquisicion_otras
    Inherits PageBase
    ''' ---------------------------------------------------------------------------------------------
    ''' <summary>
    ''' Procedimiento del Formulario el cual ejecuta funciones al realizar un refresco de la Pagina
    ''' </summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    '''   	[Jonatan Abregu Chalco]	30/03/2009	Created
    ''' </history>
    ''' ---------------------------------------------------------------------------------------------
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            pCargarMaterial()
            pCargarAdquisiciones()
        End If
    End Sub
    Private Sub pCargarMaterial()
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Try
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            ucEtiquetaMaterial1.pPintar(BE_MATERIAL, False)
            hdnID_TIPO_MATERIAL.Value = Dame_Texto(BE_MATERIAL.ID_TIPO_MATERIAL)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
        End Try
    End Sub

    Public Sub pCargarAdquisiciones()
        Dim BL_ADQUISICION As New BL.BL_ADQUISICION
        Dim BE_ADQUISICION As New BE.BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.lst(BE_ADQUISICION)
            If hdnID_TIPO_MATERIAL.Value = "1" Then
                _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("NU_ADQUISICION DESC"))
                Pager1.bindDataWithPaging(rptADQUISICION_MONOGRAFICO, _RESULTADO)
                rptADQUISICION_PUBLICACION.Visible = False
            ElseIf hdnID_TIPO_MATERIAL.Value = "3" Then
                _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("TX_ANO DESC,NU_ADQUISICION DESC"))
                Pager1.bindDataWithPaging(rptADQUISICION_PUBLICACION, _RESULTADO)
                rptADQUISICION_MONOGRAFICO.Visible = False
            End If
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub
    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pCargarAdquisiciones()
    End Sub
End Class
