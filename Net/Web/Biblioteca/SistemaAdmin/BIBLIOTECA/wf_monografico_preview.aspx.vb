Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones, UTILITARIO, BE, BL
Imports System.IO
Imports System.Text
Imports System.Collections.Generic
Partial Class wf_monografico_preview
    Inherits PageBase
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            pCargarMaterial()
            ' pCargarAnalisisMonograficos()
            pCargarAdquisiciones()
        Else
            'If hdnBANDERA.Value = "ELIMINAANALISISMONOGRAFICO" Then
            '    hdnBANDERA.Value = ""
            '    pEliminarAnalisisMonografico()
            'Else
            If hdnBANDERA.Value = "ELIMINAADQUISICION" Then
                hdnBANDERA.Value = ""
                pEliminarAquisicion()
            ElseIf hdnBANDERA.Value = "BUSCA" Then
                hdnBANDERA.Value = ""
                'pCargarAnalisisMonograficos()
                pCargarAdquisiciones()
            ElseIf hdnBANDERA.Value = "ELIMINARARCHIVO" Then
                hdnBANDERA.Value = ""
                pEliminarArchivo()
            ElseIf hdnBANDERA.Value = "CARGARARCHIVO" Then
                hdnBANDERA.Value = ""
                'pCargarAnalisisMonograficos()
                pCargarArchivos()
            End If
        End If
    End Sub
    Public Sub pCargarMaterial()
        Dim BL_MATERIAL As New BL_MATERIAL
        Dim BE_MATERIAL As New BE_MATERIAL
        'Dim BL_CARATULA As New BL_CARATULA
        'Dim BE_CARATULA As New BE_CARATULA
        Try
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)

            hdnID_TIPO_MATERIAL.Value = Dame_Texto(BE_MATERIAL.ID_TIPO_MATERIAL)

            'If BE_MATERIAL.SIG_FG_COLECCION = "1" Then
            '    lblSIG_COLECCION.InnerText = "Colección"
            '    lblSIG_PREFIJO.InnerText = BE_MATERIAL.SIG_TX_PREFIJO
            'End If
            'lblCLASIFICACION.InnerText = BE_MATERIAL.SIG_TX_CLASIFICACION
            'lblNOTACION_INTERNA.InnerText = BE_MATERIAL.SIG_TX_NOTACION_INTERNA
            'lblNUMERO_EDICION.InnerText = BE_MATERIAL.SIG_TX_NUM_EDICION
            'lblANO.InnerText = BE_MATERIAL.SIG_TX_ANO

            lblID.InnerText = "Codigo " & fCerosIzquierda(BE_MATERIAL.ID_MATERIAL, QT_CEROS_MATERIAL)
           
         
            lblTITULO.InnerText = BE_MATERIAL.TX_TITULO_MATERIAL
            lblEDICION.InnerText = BE_MATERIAL.TX_EDICION
            lblNU_PAGINAS.InnerText = BE_MATERIAL.DES_TX_PAGINA
            lblTOMO.InnerText = BE_MATERIAL.DES_TX_TOMO
            lblTIPO_MEDIO.InnerText = BE_MATERIAL.TX_TIPO_MEDIO
            lblCIUDAD.InnerText = BE_MATERIAL.PIE_TX_CIUDAD
            lblEDITORIAL.InnerText = BE_MATERIAL.TX_EDITORIAL
            lblPIE_ANO.InnerText = BE_MATERIAL.PIE_TX_ANO
            lblNOMBRE_COLECCION.InnerText = BE_MATERIAL.SER_TX_NOM_COLECCION
            lblNOTAS_GENERALES.InnerText = BE_MATERIAL.TX_NOTACION_GENERAL
            lblSUB_SERIE.InnerText = BE_MATERIAL.SER_TX_SUBSERIE
            lblISBN.InnerText = BE_MATERIAL.TX_ISBN
            lblISSN.InnerText = BE_MATERIAL.TX_ISSN
            lblRESUMEN.InnerText = BE_MATERIAL.TX_RESUMEN
            lblDESCRIPTORES.InnerText = BE_MATERIAL.TX_DESCRIPTOR
            lblAUTOR.InnerText = BE_MATERIAL.TX_AUTOR_MATERIAL
            hdnID_TIPO_MATERIAL.Value = Dame_Texto(BE_MATERIAL.ID_TIPO_MATERIAL)
            lblIDIOMA.InnerText = BE_MATERIAL.TX_IDIOMA
            'p_Cargar_Caratula(id_material)

            'Cargar Caratula
            'BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)

            'BE_CARATULA = BL_CARATULA.ID(BE_CARATULA)
            'ucCargarArchivo1.FL_EXISTE = BE_CARATULA.FL_EXISTE
            'ucCargarArchivo1.TX_NOMBRE_ARCHIVO = BE_CARATULA.TX_NOMBRE_ARCHIVO
            'ucCargarArchivo1.TX_FORMATO = BE_CARATULA.TX_FORMATO
            'ucCargarArchivo1.TX_URL = "hdlCaratula.ashx?ID_MATERIAL=" & hdnID_MATERIAL.Value
            'ucCargarArchivo1.pVerArchivo()
            pCargarArchivos()
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
            'BL_CARATULA.Dispose()
            'BL_CARATULA = Nothing
            'BE_CARATULA = Nothing
        End Try
    End Sub

    Private Sub pCargarAdquisiciones()
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim ADQUISICION As New BE_ADQUISICION
        Try
            ADQUISICION.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            Dim _RESULTADO As List(Of BE.BE_ADQUISICION) = BL_ADQUISICION.lst(ADQUISICION)
            _RESULTADO.Sort(New Sorter(Of BE.BE_ADQUISICION)("NU_ADQUISICION DESC"))
            Pager1.bindDataWithPaging(rptADQUISICION, _RESULTADO)
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            ADQUISICION.Dispose()
            ADQUISICION = Nothing
        End Try

    End Sub
    'Private Sub pCargarAnalisisMonograficos()
    '    Dim BL_ANALITICO As New BL_ANALITICO
    '    Dim ANALITICO As New BE_ANALITICO
    '    Try
    '        ANALITICO.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
    '        Dim LST_ANALITICO As List(Of BE.BE_ANALITICO) = BL_ANALITICO.lst_x_material(ANALITICO)
    '        Pager2.bindDataWithPaging(rptANALITICO, LST_ANALITICO)
    '    Catch ex As Exception
    '        ShowErrorMessage(ex)
    '    Finally
    '        BL_ANALITICO.Dispose()
    '        BL_ANALITICO = Nothing
    '        ANALITICO.Dispose()
    '        ANALITICO = Nothing
    '    End Try
    'End Sub
    Private Sub pEliminarAquisicion()
        Dim BL_ADQUISICION As New BL_ADQUISICION
        Dim BE_ADQUISICION As New BE_ADQUISICION
        Try
            BE_ADQUISICION.ID_ADQUISICION = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_ADQUISICION.DEL(BE_ADQUISICION)
            'pCargarAnalisisMonograficos()
            pCargarAdquisiciones()
            Msg("Se elimino la Adquisición")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_ADQUISICION.Dispose()
            BL_ADQUISICION = Nothing
            BE_ADQUISICION.Dispose()
            BE_ADQUISICION = Nothing
        End Try
    End Sub
    'Private Sub pEliminarAnalisisMonografico()
    '    Dim BL_ANALITICO As New BL_ANALITICO
    '    Dim BE_ANALITICO As New BE_ANALITICO
    '    Try
    '        BE_ANALITICO.ID_ANALITICO = Dame_Entero(hdnCODIGO.Value)
    '        hdnCODIGO.Value = ""
    '        BL_ANALITICO.DEL(BE_ANALITICO)
    '        'pCargarAnalisisMonograficos()
    '        pCargarAdquisiciones()
    '        Msg("Se elimino el Análisis Monográfico")
    '    Catch ex As Exception
    '        ShowErrorMessage(ex)
    '    Finally
    '        BL_ANALITICO.Dispose()
    '        BL_ANALITICO = Nothing
    '        BE_ANALITICO.Dispose()
    '        BE_ANALITICO = Nothing
    '    End Try
    'End Sub

    Private Sub Pager2_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager2.PageIndexChanged
        'pCargarAnalisisMonograficos()
        pCargarAdquisiciones()
    End Sub

    Private Sub Pager1_PageIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Pager1.PageIndexChanged
        'pCargarAnalisisMonograficos()
        pCargarAdquisiciones()
    End Sub


    Private Sub pEliminarArchivo()
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Try
            BE_CARATULA.ID_CARATULA = Dame_Entero(hdnCODIGO.Value)
            hdnCODIGO.Value = ""
            BL_CARATULA.DEL(BE_CARATULA)
            pCargarArchivos()
            Msg("Se elimino el Archivo")
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CARATULA = Nothing
            BE_CARATULA = Nothing
        End Try
    End Sub

    Public Sub pCargarArchivos()
        Dim BL_CARATULA As New BL_CARATULA
        Dim BE_CARATULA As New BE_CARATULA
        Dim CARATULA_COL As New List(Of BE_CARATULA)
        Try
            'Cargar Caratula
            BE_CARATULA.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            CARATULA_COL = BL_CARATULA.LST_X_MATERIAL(BE_CARATULA)
            rptARCHIVO.DataSource = CARATULA_COL
            rptARCHIVO.DataBind()
        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_CARATULA.Dispose()
            BL_CARATULA = Nothing
            BE_CARATULA = Nothing
        End Try
    End Sub

    Private Sub rptARCHIVO_ItemDataBound(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.RepeaterItemEventArgs) Handles rptARCHIVO.ItemDataBound
        If e.Item.ItemType = ListItemType.AlternatingItem Or e.Item.ItemType = ListItemType.Item Then
            Dim superbox As HtmlAnchor = CType(e.Item.FindControl("superbox"), HtmlAnchor)
            superbox.Attributes.Remove("href")
            superbox.Attributes.Add("href", "hdlCaratula.ashx?ID_CARATULA=" & Dame_Texto(DataBinder.Eval(e.Item.DataItem, "ID_CARATULA")))
            If Dame_Texto(DataBinder.Eval(e.Item.DataItem, "TX_FORMATO")).Equals("PDF") Then
                superbox.Attributes.Remove("rel")
                superbox.Attributes.Remove("id")
                superbox.Attributes.Add("target", "_blank")

            End If
        End If
    End Sub
End Class