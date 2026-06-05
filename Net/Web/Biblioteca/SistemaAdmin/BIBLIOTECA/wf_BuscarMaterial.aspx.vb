Option Strict On
Option Explicit On
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Imports System.Text
Partial Class wf_BuscarMaterial
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminarMaterial()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "CAMBIAESTADO" Then
                hdnBANDERA.Value = ""
                pModificaEstado()
            End If
        End If
    End Sub
    Private Sub pEliminarMaterial()
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BL_ANALITICO As New BL.BL_ANALITICO
        Dim BE_ANALITICO As New BE.BE_ANALITICO
        Try
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            If Dame_Entero(IL(0)) = 1 Or Dame_Entero(IL(0)) = 2 Or Dame_Entero(IL(0)) = 3 Then
                BE_MATERIAL.ID_MATERIAL = Dame_Entero(IL(1))
                BL_MATERIAL.DEL(BE_MATERIAL)
            ElseIf Dame_Entero(IL(0)) = 4 Or Dame_Entero(IL(0)) = 5 Then
                BE_ANALITICO.ID_ANALITICO = Dame_Entero(IL(2))
                BL_ANALITICO.DEL(BE_ANALITICO)
            End If
            ucCriterioMaterial1.pCargarCriterios(True)
            IL = Nothing
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            BL_ANALITICO.DISPOSE()
            BL_ANALITICO = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
        End Try
    End Sub

    Private Sub pModificaEstado()
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BL_ANALITICO As New BL.BL_ANALITICO
        Dim BE_ANALITICO As New BE.BE_ANALITICO
        'ID_TIPO_MATERIAL + 'X' + ID_MATERIAL + 'X' + ID_ANALITICO + 'X' + $(cboESTADO_).val());
        Try
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            Dim ID_TIPO_MATERIAL As Integer = Dame_Entero(IL(0))
            If ID_TIPO_MATERIAL = 1 Or ID_TIPO_MATERIAL = 2 Or ID_TIPO_MATERIAL = 3 Then
                BE_MATERIAL.ID_MATERIAL = Dame_Entero(IL(1))
                BE_MATERIAL.ID_EST_REG = Dame_Entero(IL(3))
                BL_MATERIAL.EDIT_EST(BE_MATERIAL)
            ElseIf ID_TIPO_MATERIAL = 4 Or ID_TIPO_MATERIAL = 5 Then
                BE_ANALITICO.ID_ANALITICO = Dame_Entero(IL(2))
                BE_ANALITICO.ID_EST_REG = Dame_Entero(IL(3))
                BL_ANALITICO.EDIT_EST(BE_ANALITICO)
            End If
            ucCriterioMaterial1.pCargarCriterios(True)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ANALITICO.DISPOSE()
            BL_ANALITICO = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Sub


    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        ucCriterioMaterial1.pCargarCriterios(False)
    End Sub

    Private Sub ucCriterioMaterial1_eBuscar(ByVal BE_MATERIAL As BE_MATERIAL, ByVal BE_ANALITICO As BE_ANALITICO, ByVal FL_BUSCA As Boolean) Handles ucCriterioMaterial1.eBuscar
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BL_ANALITICO As New BL_ANALITICO
        Try
            Dim LST_MATERIAL As New List(Of BE.BE_MATERIAL)
            Dim LST_ANALITICO As New List(Of BE.BE_ANALITICO)

            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0
                If BE_MATERIAL IsNot Nothing Then
                    LST_MATERIAL = BL_MATERIAL.lst(BE_MATERIAL)
                End If
                If BE_ANALITICO IsNot Nothing Then
                    LST_ANALITICO = BL_ANALITICO.LST(BE_ANALITICO)
                    For I = 0 To LST_ANALITICO.Count - 1
                        Dim _ITEM As New BE.BE_MATERIAL
                        _ITEM.ID_MATERIAL = LST_ANALITICO.Item(I).ID_MATERIAL
                        _ITEM.ID_ANALITICO = LST_ANALITICO.Item(I).ID_ANALITICO
                        _ITEM.ID_ADQUISICION = LST_ANALITICO.Item(I).ID_ADQUISICION
                        _ITEM.TX_SIGNATURA_BUSQUEDA = LST_ANALITICO.Item(I).TX_SIGNATURA_BUSQUEDA
                        _ITEM.TX_AUTOR_MATERIAL = LST_ANALITICO.Item(I).TX_AUTOR_ANALITICO
                        _ITEM.TX_TITULO_MATERIAL = LST_ANALITICO.Item(I).TX_TITULO_ANALITICO
                        _ITEM.TX_TITULO_ANALITICO = "<br>(<font color=#808080>En: Titulo: </font>" & LST_ANALITICO.Item(I).TX_TITULO_MATERIAL
                        _ITEM.TX_AUTOR_ANALITICO = " <font color=#808080>Autor:&nbsp;</font>" & LST_ANALITICO.Item(I).TX_AUTOR_MATERIAL & ")"

                        _ITEM.ID_TIPO_MATERIAL = LST_ANALITICO.Item(I).ID_TIPO_MATERIAL
                        _ITEM.TX_TIPO_MATERIAL = LST_ANALITICO.Item(I).TX_TIPO_ANALITICO

                        _ITEM.ID_EST_REG = LST_ANALITICO.Item(I).ID_EST_REG
                        _ITEM.FE_CRE = LST_ANALITICO.Item(I).FE_CRE
                        LST_MATERIAL.Add(_ITEM)
                    Next I
                    LST_ANALITICO.Clear()
                    LST_ANALITICO = Nothing
                End If
                Session("LST_MATERIAL") = fSerializar(Of BE.BE_MATERIAL)(LST_MATERIAL)
            Else
                LST_MATERIAL = fDesSerializar(Of BE.BE_MATERIAL)(LST_MATERIAL, CType(Session("LST_MATERIAL"), String))
            End If

            Pager1.bindDataWithPaging(rptMATERIAL, LST_MATERIAL, 600)


        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BL_ANALITICO.DISPOSE()
            BL_ANALITICO = Nothing
        End Try
    End Sub

    Private Sub ucCriterioMaterial1_eErrorMensaje(ByVal TX_MENSAJE As String) Handles ucCriterioMaterial1.eErrorMensaje
        Err(TX_MENSAJE)
    End Sub
End Class



