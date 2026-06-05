Option Strict On
Option Explicit On 
Imports System.Xml.Serialization
Imports System.Xml
Imports System.IO
Imports System.Web.UI.WebControls
Partial Class wf_boletin_campos
    Inherits PageBase

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If (Page.IsPostBack = False) Then
            p_Llenar_Chek_List()
        End If
    End Sub
    Private Sub p_Llenar_Chek_List()
        Dim Opc_Rep As New BE.BE_OPCIONES_BOLETIN '= Me.f_Campo_Boletin()

        Me.chk_materi_mono.Items(0).Selected = Opc_Rep.FL_MONO_SIGNATURA
        Me.chk_materi_mono.Items(1).Selected = Opc_Rep.FL_MONO_AUTOR
        Me.chk_materi_mono.Items(2).Selected = Opc_Rep.FL_MONO_TITULO
        Me.chk_materi_mono.Items(3).Selected = Opc_Rep.FL_MONO_DESCRIPCION_FISICA
        Me.chk_materi_mono.Items(4).Selected = Opc_Rep.FL_MONO_PIE_DE_IMPRENTA
        Me.chk_materi_mono.Items(5).Selected = Opc_Rep.FL_MONO_SERIE
        Me.chk_materi_mono.Items(6).Selected = Opc_Rep.FL_MONO_EDICION
        Me.chk_materi_mono.Items(7).Selected = Opc_Rep.FL_MONO_ISBN
        Me.chk_materi_mono.Items(8).Selected = Opc_Rep.FL_MONO_ISSN
        Me.chk_materi_mono.Items(9).Selected = Opc_Rep.FL_MONO_NOTAS_GENERALES
        Me.chk_materi_mono.Items(10).Selected = Opc_Rep.FL_MONO_RESUMEN
        Me.chk_materi_mono.Items(11).Selected = Opc_Rep.FL_MONO_DESCRIPTOR

        'Me.chk_materi_arti.Items(0).Selected = Opc_Rep.fl_Arti_Autor
        'Me.chk_materi_arti.Items(1).Selected = Opc_Rep.fl_Arti_Titulo
        'Me.chk_materi_arti.Items(2).Selected = Opc_Rep.fl_Arti_Cantidad_de_paginas
        'Me.chk_materi_arti.Items(3).Selected = Opc_Rep.fl_Arti_Fecha_de_publicacion
        'Me.chk_materi_arti.Items(4).Selected = Opc_Rep.fl_Arti_Fuente
        'Me.chk_materi_arti.Items(5).Selected = Opc_Rep.fl_Arti_Resumen
        'Me.chk_materi_arti.Items(6).Selected = Opc_Rep.fl_Arti_Descriptor

        'Me.chk_materi_publi.Items(0).Selected = Opc_Rep.fl_Publ_Titulo
        'Me.chk_materi_publi.Items(1).Selected = Opc_Rep.fl_Publ_Lugar
        'Me.chk_materi_publi.Items(2).Selected = Opc_Rep.fl_Publ_Editorial
        'Me.chk_materi_publi.Items(3).Selected = Opc_Rep.fl_Publ_Periodicidad
        'Me.chk_materi_publi.Items(4).Selected = Opc_Rep.fl_Publ_ISSN
        'Me.chk_materi_publi.Items(5).Selected = Opc_Rep.fl_Publ_Descriptor

        Me.chk_materi_analit_mono.Items(0).Selected = Opc_Rep.FL_ANALIT_MONO_AUTOR
        Me.chk_materi_analit_mono.Items(1).Selected = Opc_Rep.FL_ANALIT_MONO_TITULO
        Me.chk_materi_analit_mono.Items(2).Selected = Opc_Rep.FL_ANALIT_MONO_PAGINAS
        Me.chk_materi_analit_mono.Items(3).Selected = Opc_Rep.FL_ANALIT_MONO_RESUMEN
        Me.chk_materi_analit_mono.Items(4).Selected = Opc_Rep.FL_ANALIT_MONO_DESCRIPTOR
        Me.chk_materi_analit_mono.Items(5).Selected = Opc_Rep.FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO
        Me.chk_materi_analit_mono.Items(6).Selected = Opc_Rep.FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO
        Me.chk_materi_analit_mono.Items(7).Selected = Opc_Rep.FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO

        Me.chk_materi_analit_publi.Items(0).Selected = Opc_Rep.FL_ANALIT_PUBLI_AUTOR
        Me.chk_materi_analit_publi.Items(1).Selected = Opc_Rep.FL_ANALIT_PUBLI_TITULO
        Me.chk_materi_analit_publi.Items(2).Selected = Opc_Rep.FL_ANALIT_PUBLI_PAGINAS
        Me.chk_materi_analit_publi.Items(3).Selected = Opc_Rep.FL_ANALIT_PUBLI_RESUMEN
        Me.chk_materi_analit_publi.Items(4).Selected = Opc_Rep.FL_ANALIT_PUBLI_DESCRIPTOR
        Me.chk_materi_analit_publi.Items(5).Selected = Opc_Rep.FL_ANALIT_PUBLI_ADQUISICION
        Me.chk_materi_analit_publi.Items(6).Selected = Opc_Rep.FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION
        Me.chk_materi_analit_publi.Items(7).Selected = Opc_Rep.FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION
        Me.chk_materi_analit_publi.Items(8).Selected = Opc_Rep.FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION

        Opc_Rep = Nothing

    End Sub

    Private Sub p_Grabar_Chek_List()
        Dim Opc_Rep As New BE.BE_OPCIONES_BOLETIN
        Opc_Rep.fl_Mono_Signatura = Me.chk_materi_mono.Items(0).Selected
        Opc_Rep.fl_Mono_Autor = Me.chk_materi_mono.Items(1).Selected
        Opc_Rep.fl_Mono_Titulo = Me.chk_materi_mono.Items(2).Selected
        Opc_Rep.fl_Mono_Descripcion_fisica = Me.chk_materi_mono.Items(3).Selected
        Opc_Rep.fl_Mono_Pie_de_Imprenta = Me.chk_materi_mono.Items(4).Selected
        Opc_Rep.fl_Mono_Serie = Me.chk_materi_mono.Items(5).Selected
        Opc_Rep.fl_Mono_Edicion = Me.chk_materi_mono.Items(6).Selected
        Opc_Rep.fl_Mono_ISBN = Me.chk_materi_mono.Items(7).Selected
        Opc_Rep.fl_Mono_ISSN = Me.chk_materi_mono.Items(8).Selected
        Opc_Rep.fl_Mono_Notas_generales = Me.chk_materi_mono.Items(9).Selected
        Opc_Rep.fl_Mono_Resumen = Me.chk_materi_mono.Items(10).Selected
        Opc_Rep.fl_Mono_Descriptor = Me.chk_materi_mono.Items(11).Selected

        'Opc_Rep.fl_Arti_Autor = Me.chk_materi_arti.Items(0).Selected
        'Opc_Rep.fl_Arti_Titulo = Me.chk_materi_arti.Items(1).Selected
        'Opc_Rep.fl_Arti_Cantidad_de_paginas = Me.chk_materi_arti.Items(2).Selected
        'Opc_Rep.fl_Arti_Fecha_de_publicacion = Me.chk_materi_arti.Items(3).Selected
        'Opc_Rep.fl_Arti_Fuente = Me.chk_materi_arti.Items(4).Selected
        'Opc_Rep.fl_Arti_Resumen = Me.chk_materi_arti.Items(5).Selected
        'Opc_Rep.fl_Arti_Descriptor = Me.chk_materi_arti.Items(6).Selected

        'Opc_Rep.fl_Publ_Titulo = Me.chk_materi_publi.Items(0).Selected
        'Opc_Rep.fl_Publ_Lugar = Me.chk_materi_publi.Items(1).Selected
        'Opc_Rep.fl_Publ_Editorial = Me.chk_materi_publi.Items(2).Selected
        'Opc_Rep.fl_Publ_Periodicidad = Me.chk_materi_publi.Items(3).Selected
        'Opc_Rep.fl_Publ_ISSN = Me.chk_materi_publi.Items(4).Selected
        'Opc_Rep.fl_Publ_Descriptor = Me.chk_materi_publi.Items(5).Selected

        Opc_Rep.fl_Analit_Mono_Autor = Me.chk_materi_analit_mono.Items(0).Selected
        Opc_Rep.fl_Analit_Mono_Titulo = Me.chk_materi_analit_mono.Items(1).Selected
        Opc_Rep.fl_Analit_Mono_Paginas = Me.chk_materi_analit_mono.Items(2).Selected
        Opc_Rep.fl_Analit_Mono_Resumen = Me.chk_materi_analit_mono.Items(3).Selected
        Opc_Rep.fl_Analit_Mono_Descriptor = Me.chk_materi_analit_mono.Items(4).Selected
        Opc_Rep.fl_Analit_Mono_Encabezado_Titulo_Monografico = Me.chk_materi_analit_mono.Items(5).Selected
        Opc_Rep.fl_Analit_Mono_Encabezado_Autor_Monografico = Me.chk_materi_analit_mono.Items(6).Selected
        Opc_Rep.fl_Analit_Mono_Encabezado_Signatura_Monografico = Me.chk_materi_analit_mono.Items(7).Selected


        Opc_Rep.fl_Analit_Publi_Autor = Me.chk_materi_analit_publi.Items(0).Selected
        Opc_Rep.fl_Analit_Publi_Titulo = Me.chk_materi_analit_publi.Items(1).Selected
        Opc_Rep.fl_Analit_Publi_Paginas = Me.chk_materi_analit_publi.Items(2).Selected
        Opc_Rep.fl_Analit_Publi_Resumen = Me.chk_materi_analit_publi.Items(3).Selected
        Opc_Rep.fl_Analit_Publi_Descriptor = Me.chk_materi_analit_publi.Items(4).Selected

        Opc_Rep.fl_Analit_Publi_Adquisicion = Me.chk_materi_analit_publi.Items(5).Selected
        Opc_Rep.fl_Analit_Publi_Encabezado_Titulo_Publicacion = Me.chk_materi_analit_publi.Items(6).Selected
        Opc_Rep.fl_Analit_Publi_Encabezado_Lugar_Publicacion = Me.chk_materi_analit_publi.Items(7).Selected
        Opc_Rep.fl_Analit_Publi_Encabezado_Periodicidad_Publicacion = Me.chk_materi_analit_publi.Items(8).Selected


        'Me.f_Campo_Boletin(True, Opc_Rep)
    End Sub

    Private Sub btn_grabar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btn_grabar.Click
        p_Grabar_Chek_List()
    End Sub

End Class




