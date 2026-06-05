Option Strict On
Option Explicit On
Imports JNE.UTILITARIO.Funciones, BE, BL
Imports System.Collections.Generic
Partial Class frm_Catalogo
    Inherits PageBase
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
        Else
            If Not Dame_Texto(hdnBANDERA.Value) Is Nothing Then
                pCargarMateriales()
            End If
        End If
    End Sub
    Private Sub pCargarMateriales(Optional ByVal FL_BUSCA As Boolean = True)
        If Dame_Texto(txtBusca.Value) Is Nothing Then Err("Ingrese criterio de busqueda")
        If Err() Then Exit Sub
        Dim BE_MATERIAL As New BE_MATERIAL
        Dim BE_ANALITICO As New BE_ANALITICO
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BL_ANALITICO As New BL_ANALITICO
        Dim MATERIAL_COL As New List(Of BE.BE_MATERIAL)

        Try
            Dim TX_BUSCA As String = fCambiaMayusculas(txtBusca.Value)
            If hdnBANDERA.Value = "BUSCANORMAL" Then
                If optBuscarLibro.SelectedValue = "01" Then
                    BE_MATERIAL.TX_AUTOR_MATERIAL = TX_BUSCA
                    BE_ANALITICO.TX_AUTOR_ANALITICO = TX_BUSCA
                ElseIf optBuscarLibro.SelectedValue = "02" Then
                    BE_ANALITICO.TX_TITULO_ANALITICO = TX_BUSCA
                    BE_MATERIAL.TX_TITULO_MATERIAL = TX_BUSCA
                ElseIf optBuscarLibro.SelectedValue = "03" Then
                    BE_MATERIAL.TX_DESCRIPTOR = TX_BUSCA
                    BE_ANALITICO.TX_DESCRIPTOR = TX_BUSCA
                ElseIf optBuscarLibro.SelectedValue = "04" Then
                    BE_MATERIAL.TX_TODOS = TX_BUSCA
                    BE_ANALITICO.TX_TODOS = TX_BUSCA
                End If
            ElseIf hdnBANDERA.Value = "BUSCAAUTOR" Then
                BE_MATERIAL.ID_AUTOR = Dame_Entero(hdnCODIGO.Value)
                BE_ANALITICO.ID_AUTOR = Dame_Entero(hdnCODIGO.Value)
            ElseIf hdnBANDERA.Value = "BUSCADESCRIPTOR" Then
                BE_MATERIAL.ID_DESCRIPTOR = Dame_Entero(hdnCODIGO.Value)
                BE_ANALITICO.ID_DESCRIPTOR = Dame_Entero(hdnCODIGO.Value)
            End If
            hdnBANDERA.Value = ""
            If FL_BUSCA = True Then
                MATERIAL_COL = BL_MATERIAL.lst(BE_MATERIAL)
                Dim ANALITICO_COL As List(Of BE_ANALITICO) = BL_ANALITICO.lst(BE_ANALITICO)

                '_ITEM.ID_MATERIAL = Dame_Entero(dr("ID_MATERIAL"))
                '_ITEM.TX_SIGNATURA_MATERIAL = Dame_Texto(dr("TX_SIGNATURA_MATERIAL"))
                '_ITEM.TX_TIPO_MATERIAL = Dame_Texto(dr("TX_TIPO_MATERIAL"))
                '_ITEM.TX_DESCRIPTOR = Dame_Texto(dr("TX_DESCRIPTOR_MATERIAL"))

                '_ITEM.ID_TIPO_MATERIAL = Dame_Entero(dr("ID_TIPO_MATERIAL"))
                '_ITEM.TX_TITULO_MATERIAL = Dame_Texto(dr("TX_TITULO_MATERIAL"))
                '_ITEM.TX_AUTOR_MATERIAL = Dame_Texto(dr("TX_AUTOR_MATERIAL"))

                For I = 0 To ANALITICO_COL.Count - 1
                    Dim _ITEM As New BE_MATERIAL
                    _ITEM.ID_MATERIAL = ANALITICO_COL.Item(I).ID_MATERIAL
                    _ITEM.ID_TIPO_MATERIAL = ANALITICO_COL.Item(I).ID_TIPO_MATERIAL
                    _ITEM.ID_ANALITICO = ANALITICO_COL.Item(I).ID_ANALITICO
                    _ITEM.TX_DESCRIPTOR = ANALITICO_COL.Item(I).TX_DESCRIPTOR
                    '_ITEM.TX_TITULO_ANALITICO = ANALITICO_COL.Item(I).TX_TITULO_ANALITICO
                    '_ITEM.TX_AUTOR_ANALITICO = ANALITICO_COL.Item(I).TX_AUTOR_ANALITICO
                    _ITEM.TX_TITULO_MATERIAL = ANALITICO_COL.Item(I).TX_TITULO_ANALITICO
                    _ITEM.TX_AUTOR_MATERIAL = ANALITICO_COL.Item(I).TX_AUTOR_ANALITICO
                    _ITEM.TX_TIPO_MATERIAL = ANALITICO_COL.Item(I).TX_TIPO_MATERIAL
                    _ITEM.TX_SIGNATURA_MATERIAL = ANALITICO_COL.Item(I).TX_SIGNATURA_MATERIAL
                    MATERIAL_COL.Add(_ITEM)
                Next I
                ucPager1.CurrentPageIndex = 0
                Cache.Insert("cacheMaterial", fSerializar(Of BE.BE_MATERIAL)(MATERIAL_COL), Nothing, DateTime.Now.AddHours(2), Nothing)
            Else
                MATERIAL_COL = fDesSerializar(Of BE_MATERIAL)(MATERIAL_COL, CType(Cache("cacheMaterial"), String))
            End If
            ucPager1.bindDataWithPaging(rptMATERIAL, MATERIAL_COL)
            pAgregarVisita(8)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            BE_ANALITICO.Dispose()
            BE_ANALITICO = Nothing
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BL_ANALITICO.Dispose()
            BL_ANALITICO = Nothing
        End Try
    End Sub

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles ucPager1.PageIndexChanged
        pCargarMateriales(False)
    End Sub

    Private Sub rptMATERIAL_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs) Handles rptMATERIAL.ItemDataBound
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            Dim BL_CARATULA As New BL_CARATULA
            Dim BE_CARATULA As New BE_CARATULA
            Try
                BE_CARATULA.ID_MATERIAL = Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_MATERIAL"))
                BE_CARATULA = BL_CARATULA.ID(BE_CARATULA)
                If BE_CARATULA.FL_EXISTE = True Then
                    If BE_CARATULA.TX_FORMATO.Equals("PDF") Then
                        Dim aPDF As HtmlAnchor = CType(e.Item.FindControl("aPDF"), HtmlAnchor)
                        aPDF.HRef = "ashPDF.ashx?ID_MATERIAL=" & Dame_Entero(DataBinder.Eval(e.Item.DataItem, "ID_MATERIAL"))
                        aPDF.Target = "_blank"
                        aPDF.Attributes.Add("title", "Click para mostrar el archivo ..")
                    End If
                End If
            Catch ex As Exception
                ShowErrorMessage(ex)
            Finally
                BL_CARATULA.Dispose()
                BL_CARATULA = Nothing
                BE_CARATULA = Nothing
            End Try
        End If
    End Sub
End Class
