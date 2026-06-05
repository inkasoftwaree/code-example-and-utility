Option Explicit On 
Option Strict On
Imports BE.BE_BASE
Partial Class us_Menus
    Inherits PageBaseUserControl

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'If SESION_CEDIE Is Nothing Then
        '    Response.Redirect("wf_logout.aspx")
        'End If
        Try
            Dim sb As New System.Text.StringBuilder("")
            sb.Append("<span class='preload1'></span><span class='preload2'></span>")
            sb.Append("<ul id='nav'>")
            sb.Append("<li class='top'>")
            sb.Append("<a class='top_link' href='default.aspx'><span>Inicio</span></a>")
            sb.Append("</li>")
            'Mantenimientos
            sb.Append("<li class='top'>")
            sb.Append("<a  href='#' class='top_link'><span class='down'>Mantenimiento</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul class='sub'>")

            sb.Append("<li><a href='wf_autor_busqueda.aspx' title='Autores' >Autores</a></li>")
            sb.Append("<li><a href='wf_editorial_busqueda.aspx' title='Editoriales' >Editoriales</a></li>")
            sb.Append("<li><a href='wf_distribuidor_busqueda.aspx' title='Distribuidores' >Distribuidores</a></li>")
            sb.Append("<li><a href='wf_descriptor_busqueda.aspx' title='Descriptores' >Descriptores</a></li>")
            sb.Append("<li><a href='wf_cliente_busqueda.aspx' title='Clientes' >Clientes</a></li>")
            sb.Append("<li><a href='wf_fuente_busqueda.aspx' title='Fuentes Periodisticas' >Fuentes Periodisticas</a></li>")
            'Menu Compuesto
            sb.Append("<li class='mid'><a class='fly' href='#' title='Maestros' >Maestros<!--[if gte IE 7]><!--></a><!--<![endif]-->")
            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=1'>Formatos Materiales</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=2'>Idiomas</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=3'>Formas Aquisiciones</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=4'>Periodicidades</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=5'>Ubicaciones</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=11'>Paises</a></li>")
            'sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=12'>Tipos Documentos</a></li>")
            sb.Append("<li><a href='wf_tipo_busca.aspx?ID_GRUPO=8'>Secciones Periodisticas</a></li>")
            sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            sb.Append("</li>")

            sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            sb.Append("</li>")

            'For i = 0 To dv.Count - 1
            '    If dv(i)("nomb_pag").ToString = "MENUCOMPUESTOTIPO" And MenuCOmpuesto1 = False Then
            '        MenuCOmpuesto1 = True

            '    Else
            '        If idMenu <> CType(dv(i)("idMenu"), Integer) Then
            '            If Not idMenu = -1 Then

            '            End If
            '            sb.Append("<li class='top'>")
            '            sb.Append("<a  href='#' class='top_link'><span class='down'>" & dv(i)("texto").ToString & "</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            '            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul class='sub'>")

            '            sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            '            sb.Append("</li>")

            '            idMenu = CType(dv(i)("idMenu"), Integer)
            '        End If

            '        sb.Append("<li><a href='" & dv(i)("nomb_pag").ToString & "' title='" & dv(i)("accion").ToString & "' >" & dv(i)("accion").ToString & "</a></li>")
            '    End If
            'Next i

            'Registros  de Libros y Prestamos
            sb.Append("<li class='top'>")
            sb.Append("<a  href='#' class='top_link'><span class='down'>Registro</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul class='sub'>")

            sb.Append("<li><a href='wf_GestionarLibro.aspx' title='Libros' >Libros</a></li>")
            sb.Append("<li><a href='wf_GestionarPublicacionPeriodica.aspx' title='Publicaciones Periodicas' >Publicaciones Periodicas</a></li>")

            sb.Append("<li><a href='wf_prestamo_busqueda.aspx' title='Prestamos' >Prestamos</a></li>")

            sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            sb.Append("</li>")
            ' ''Busqueda de Libros
            ''sb.Append("<li class='top'>")
            ''sb.Append("<a  href='#' class='top_link'><span class='down'>Busqueda</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            ''sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul class='sub'>")

            ''sb.Append("<li><a href='wf_BuscarMaterial.aspx' title='Buscar Libro' >Libros</a></li>")

            ''sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            ''sb.Append("</li>")

            'Reportes de Libros
            sb.Append("<li class='top'>")
            sb.Append("<a  href='#' class='top_link'><span class='down'>Reportes</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]--><ul class='sub'>")

            sb.Append("<li><a href='wf_Inventario.aspx' title='Inventario de Materiales' >Inventario de Materiales</a></li>")

            sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            sb.Append("</li>")
            'Ayuda
            'Reportes de Libros
            sb.Append("<li class='top'>")
            sb.Append("<a target='_blank' title='Ayuda'   href='Manual_de_Usuario_Biblioteca_ v_1_0.doc' class='top_link'><span>?</span><!--[if gte IE 7]><!--></a><!--<![endif]-->")
            sb.Append("<!--[if lte IE 6]><table><tr><td><![endif]-->") '<ul class='sub'>")

            'sb.Append("<li><a href='wf_Inventario.aspx' title='Inventario de Materiales' >Inventario de Materiales</a></li>")

            'sb.Append("</ul><!--[if lte IE 6]></td></tr></table></a><![endif]-->")
            sb.Append("</li>")

            'Salir
            sb.Append("<li class='top'>")
            sb.Append("<a class='top_link' href='wf_logout.aspx'><span>Salir</span></a>")
            sb.Append("</li>")
            sb.Append("</ul>")
           
            Me.menu.InnerHtml = sb.ToString
        Catch ex As Exception
            Response.Write(ex.Message)
        End Try
    End Sub

End Class
