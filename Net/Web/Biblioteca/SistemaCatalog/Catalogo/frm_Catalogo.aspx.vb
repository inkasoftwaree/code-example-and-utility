Option Strict On
Option Explicit On
Imports JNE.UTILITARIO.Funciones
Imports System.Collections.Generic
Partial Class frm_Catalogo
    Inherits PageBase

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then

            'cbo_ubicacion.DataSource = Me.lst_ubicacion
            'cbo_ubicacion.DataTextField = "tx_descri"
            'cbo_ubicacion.DataValueField = "id_tipo"
            'cbo_ubicacion.DataBind()
            'cbo_ubicacion.Items.Insert(0, New ListItem("<-Todos->", "0"))
            '<select id="cbo_ubicacion_e" style="WIDTH: 90px" DataSource="<%# lst_ubicacion() %>"  DataValueField="id_tipo" DataTextField="tx_descri" runat="server" class="select" NAME="cbo_ubicacion_e"></select>
        Else
            If Not Dame_Texto(hdnBANDERA.Value) Is Nothing Then
                '1=id_autor;2=autor;3=titulo;4=Descriptor;5=todos los campos
                pCargarMateriales()
            End If
        End If
    End Sub


    Private Sub pCargarMateriales(Optional ByVal FL_BUSCA As Boolean = True)
        If Dame_Texto(txtBusca.Value) Is Nothing Then Err("Ingrese criterio de busqueda")
        If Err() Then Exit Sub
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BE_ANALITICO As New BE.BE_ANALITICO
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BL_ANALITICO As New BL.BL_ANALITICO
        Dim MATERIAL_COL As List(Of BE.BE_MATERIAL) = Nothing
        Dim I As Integer
        Try
            Dim TX_BUSCA As String = fCambiaMayusculas(txtBusca.Value)
            If hdnBANDERA.Value = "BUSCANORMAL" Then
                If optBuscarLibro.SelectedValue = "01" Then
                    BE_MATERIAL.TX_AUTOR_ANALITICO = TX_BUSCA
                    BE_ANALITICO.TX_AUTOR_MATERIAL = TX_BUSCA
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
            ElseIf hdnBANDERA.Value = "BUSCADESCRIPTOR" Then
                BE_MATERIAL.ID_DESCRIPTOR = Dame_Entero(hdnCODIGO.Value)
            End If
            hdnBANDERA.Value = ""
            If FL_BUSCA = True Then
                MATERIAL_COL = BL_MATERIAL.lst(BE_MATERIAL)
                Dim ANALITICO_COL As List(Of BE.BE_ANALITICO) = BL_ANALITICO.lst(BE_ANALITICO)

                For I = 0 To ANALITICO_COL.Count - 1
                    Dim _ITEM As New BE.BE_MATERIAL
                    _ITEM.ID_MATERIAL = ANALITICO_COL.Item(I).ID_MATERIAL
                    _ITEM.ID_ANALITICO = ANALITICO_COL.Item(I).ID_ANALITICO
                    _ITEM.TX_DESCRIPTOR = ANALITICO_COL.Item(I).TX_DESCRIPTOR
                    _ITEM.TX_TITULO_ANALITICO = ANALITICO_COL.Item(I).TX_TITULO_ANALITICO
                    _ITEM.TX_AUTOR_ANALITICO = ANALITICO_COL.Item(I).TX_AUTOR_ANALITICO
                    _ITEM.TX_TIPO_MATERIAL = ANALITICO_COL.Item(I).TX_TIPO_MATERIAL
                    _ITEM.TX_SIGNATURA_MATERIAL = ANALITICO_COL.Item(I).TX_SIGNATURA_MATERIAL
                    MATERIAL_COL.Add(_ITEM)
                Next I
                'Pager1.CurrentPageIndex = 0
                Cache.Insert("cacheMaterial", fSerializar(Of BE.BE_MATERIAL)(MATERIAL_COL), Nothing, DateTime.Now.AddHours(2), Nothing)
            Else
                MATERIAL_COL = fDesSerializar(Of BE.BE_MATERIAL)(MATERIAL_COL, CType(Cache("cacheMaterial"), String))
            End If
            ' Pager1.bindDataWithPaging(rptMATERIAL, MATERIAL_COL)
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




    'Public Function f_Adquisicion(ByVal id_tipo As Integer) As String
    '    If id_tipo = 1 Or id_tipo = 3 Then
    '        Return "Adquisicion&nbsp;&raquo;"
    '    Else
    '        Return ""
    '    End If

    'End Function

    'Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
    '    pCargarMateriales()
    'End Sub
End Class
