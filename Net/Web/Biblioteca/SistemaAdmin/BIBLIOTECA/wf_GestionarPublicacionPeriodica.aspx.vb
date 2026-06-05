Option Strict On
Option Explicit On
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Collections.Generic
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Imports System.Text
Partial Class wf_GestionarPublicacionPeriodica
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            getArea(cboUBICACION)
        Else
            If hdnBANDERA.Value.Trim.ToUpper = "ELIMINA" Then
                hdnBANDERA.Value = ""
                pEliminarMaterial()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "CAMBIAESTADONIVEL1" Then
                hdnBANDERA.Value = ""
                pModificaEstado()
            ElseIf hdnBANDERA.Value.Trim.ToUpper = "BUSCA" Then
                hdnBANDERA.Value = ""
                pBuscarLibros()
            End If
        End If
    End Sub
    Private Sub pEliminarMaterial()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BE_MATERIAL As New BE_MATERIAL
        Dim BL_ANALITICO As New BL_ANALITICO
        Dim BE_ANALITICO As New BE_ANALITICO
        Try
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            If Dame_Entero(IL(0)) = 1 Or Dame_Entero(IL(0)) = 2 Or Dame_Entero(IL(0)) = 3 Then
                BE_MATERIAL.ID_MATERIAL = Dame_Entero(IL(1))
                BL_MATERIAL.DEL(BE_MATERIAL)
            ElseIf Dame_Entero(IL(0)) = 4 Or Dame_Entero(IL(0)) = 5 Then
                BE_ANALITICO.ID_ANALITICO = Dame_Entero(IL(2))
                BL_ANALITICO.DEL(BE_ANALITICO)
            End If
            pBuscarLibros(True)
            IL = Nothing
            Msg("Se elimino la Publicación Periodica")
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
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BE_MATERIAL As New BE_MATERIAL
        Try
            Dim IL_ESTADO As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(IL_ESTADO(0))
            BE_MATERIAL.ID_EST_REG = Dame_Entero(IL_ESTADO(1))
            BL_MATERIAL.EDIT_EST(BE_MATERIAL)
            pBuscarLibros(True)
            Msg("Se Cambio el estado")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Sub


    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        pBuscarLibros(False)
    End Sub


    Public Sub pBuscarLibros(Optional ByVal FL_BUSCA As Boolean = True)
        Dim BE_MATERIAL As New BE_MATERIAL
        Dim BL_MATERIAL As New BL_MATERIAL
        Try
            divRANGO_CODIGO.Style.Remove("display")
            BE_MATERIAL.ID_TIPO_MATERIAL = 3
            If chkRANGO.Checked = True Then
                BE_MATERIAL.ID_MATERIAL_INICIAL = Dame_Entero(txtID_MATERIAL_INICIAL.Value)
                BE_MATERIAL.ID_MATERIAL_FINAL = Dame_Entero(txtID_MATERIAL_FINAL.Value)
                divRANGO_CODIGO.Style.Add("display", "block")
            Else
                divRANGO_CODIGO.Style.Add("display", "none")
            End If

            cboUBICACION.Style.Remove("display")
            If chkUBICACION.Checked = True Then
                BE_MATERIAL.ID_UBICACION = Dame_Entero(cboUBICACION.Value)
                cboUBICACION.Style.Add("display", "block")
            Else
                cboUBICACION.Style.Add("display", "none")
            End If

            Dim TX_BUSCA As String = fCambiaMayusculas(txtBUSCA.Value)

            'If TX_BUSCA Is Nothing And _
            '   (Dame_Texto(MATERIAL.FE_INICIAL) Is Nothing And Dame_Texto(MATERIAL.FE_FINAL) Is Nothing) And _
            '    MATERIAL.ID_MATERIAL_INI = 0 And _
            '    MATERIAL.ID_MATERIAL_FIN = 0 And _
            '    (MATERIAL.ID_DESCRIPTOR = 0 And MATERIAL.ID_AUTOR = 0) Then
            '    Err("Ingrese algun criterio de busqueda")
            '    Exit Sub
            'End If

            If cboOPCION.Value.Equals("1") Then
                BE_MATERIAL.TX_TITULO_MATERIAL = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("2") Then
                BE_MATERIAL.TX_AUTOR_MATERIAL = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("3") Then
                BE_MATERIAL.TX_DESCRIPTOR = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("4") Then
                BE_MATERIAL.PIE_TX_CIUDAD = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("5") Then
                BE_MATERIAL.TX_EDITORIAL = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("6") Then
                BE_MATERIAL.TX_SIGNATURA_BUSQUEDA = TX_BUSCA
            ElseIf cboOPCION.Value.Equals("7") Then
                BE_MATERIAL.TX_TODOS = TX_BUSCA
            End If

            'If FL_MATERIAL = False Then
            '    MATERIAL = Nothing
            'End If


            'If FL_MATERIAL = False Then
            '    Err("Ingrese algun criterio en el campo criterio")
            '    Exit Sub
            'End If


            Dim MATERIAL_COL As New List(Of BE_MATERIAL)

            If FL_BUSCA = True Then
                Pager1.CurrentPageIndex = 0

                MATERIAL_COL = BL_MATERIAL.lst(BE_MATERIAL)

                Session("MATERIAL_COL") = fSerializar(Of BE.BE_MATERIAL)(MATERIAL_COL)
            Else
                MATERIAL_COL = fDesSerializar(Of BE.BE_MATERIAL)(MATERIAL_COL, CType(Session("MATERIAL_COL"), String))
            End If

            Pager1.bindDataWithPaging(rptMATERIAL, MATERIAL_COL, 600)

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
        End Try

    End Sub

    Public Function fCargarAdquisiciones(ByVal ID_MATERIAL As Integer) As List(Of BE_ADQUISICION)
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim ADQUISICION As New BE_ADQUISICION
        Try
            ADQUISICION.ID_MATERIAL = ID_MATERIAL
            Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.LST(ADQUISICION)
            _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("TX_ANO, NU_ADQUISICION DESC"))
            Return _RESULTADO
        Catch ex As Exception
            ShowErrorMessage(ex)
            Return Nothing
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            ADQUISICION.Dispose()
            ADQUISICION = Nothing
        End Try
    End Function

End Class



