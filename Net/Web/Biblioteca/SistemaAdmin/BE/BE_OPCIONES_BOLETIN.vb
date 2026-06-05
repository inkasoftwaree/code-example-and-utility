Option Strict On
Option Explicit On 
Imports System.Runtime.Serialization
<Serializable()> _
<DataContract()> _
Public Class BE_OPCIONES_BOLETIN
    Private FL_MONO_DESCRIPCION_FISICA_ As Boolean = True
    Private FL_MONO_FECHA_DE_INGRESO_ As Boolean = True
    Private FL_MONO_PIE_DE_IMPRENTA_ As Boolean = True
    Private FL_MONO_SERIE_ As Boolean = True
    Private FL_MONO_SIGNATURA_ As Boolean = True
    Private FL_MONO_DESCRIPTOR_ As Boolean = True
    Private FL_MONO_EDICION_ As Boolean = True
    Private FL_MONO_ISBN_ As Boolean = True
    Private FL_MONO_ISSN_ As Boolean = True
    Private FL_MONO_NOTAS_GENERALES_ As Boolean = True
    Private FL_MONO_RESUMEN_ As Boolean = True
    Private FL_MONO_TITULO_ As Boolean = True
    Private FL_MONO_AUTOR_ As Boolean = True
    Private FL_MONO_TIPO_DE_MATERIAL_ As Boolean = True


    Private FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO_ As Boolean = True ''''
    Private FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO_ As Boolean = True ''''
    Private FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO_ As Boolean = True ''''
    Private FL_ANALIT_MONO_PAGINAS_ As Boolean = True
    Private FL_ANALIT_MONO_DESCRIPTOR_ As Boolean = True
    Private FL_ANALIT_MONO_RESUMEN_ As Boolean = True
    Private FL_ANALIT_MONO_TITULO_ As Boolean = True
    Private FL_ANALIT_MONO_AUTOR_ As Boolean = True


    Private FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION_ As Boolean = True ''''
    Private FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION_ As Boolean = True ''''
    Private FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION_ As Boolean = True ''''
    Private FL_ANALIT_PUBLI_TITULO_ As Boolean = True
    Private FL_ANALIT_PUBLI_PAGINAS_ As Boolean = True
    Private FL_ANALIT_PUBLI_DESCRIPTOR_ As Boolean = True
    Private FL_ANALIT_PUBLI_RESUMEN_ As Boolean = True
    Private FL_ANALIT_PUBLI_AUTOR_ As Boolean = True
    Private FL_ANALIT_PUBLI_ADQUISICION_ As Boolean = True ''''

    Private FL_PUBL_EDITORIAL_ As Boolean = True
    Private FL_PUBL_DESCRIPTOR_ As Boolean = True
    Private FL_PUBL_ISSN_ As Boolean = True
    Private FL_PUBL_LUGAR_ As Boolean = True
    Private FL_PUBL_TITULO_ As Boolean = True
    Private FL_PUBL_PERIODICIDAD_ As Boolean = True
    <DataMember(Name:="FL_MONO_DESCRIPCION_FISICA")> _
    Public Property FL_MONO_DESCRIPCION_FISICA() As Boolean
        Get
            Return FL_MONO_DESCRIPCION_FISICA_
        End Get
        Set(ByVal value As Boolean)
            FL_MONO_DESCRIPCION_FISICA_ = value
        End Set
    End Property
    <DataMember(Name:="FL_MONO_FECHA_DE_INGRESO")> _
    Public Property FL_MONO_FECHA_DE_INGRESO() As Boolean
        Get
            Return FL_MONO_FECHA_DE_INGRESO_
        End Get
        Set(ByVal value As Boolean)
            FL_MONO_FECHA_DE_INGRESO_ = value
        End Set
    End Property
    <DataMember(Name:="FL_MONO_PIE_DE_IMPRENTA")> _
    Public Property FL_MONO_PIE_DE_IMPRENTA() As Boolean
        Get
            Return FL_MONO_PIE_DE_IMPRENTA_
        End Get
        Set(ByVal value As Boolean)
            FL_MONO_PIE_DE_IMPRENTA_ = value
        End Set
    End Property
    <DataMember(Name:="FL_MONO_SERIE")> _
    Public Property FL_MONO_SERIE() As Boolean
        Get
            Return FL_MONO_SERIE_
        End Get
        Set(ByVal value As Boolean)
            FL_MONO_SERIE_ = value
        End Set
    End Property
    <DataMember(Name:="FL_MONO_SIGNATURA")> _
    Public Property FL_MONO_SIGNATURA() As Boolean
        Get
            Return FL_MONO_SIGNATURA_
        End Get
        Set(ByVal value As Boolean)
            FL_MONO_SIGNATURA_ = value
        End Set
    End Property
    <DataMember(Name:="FL_MONO_DESCRIPTOR")> _
    Public Property FL_MONO_DESCRIPTOR() As Boolean
        Get
            Return FL_MONO_DESCRIPTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_DESCRIPTOR_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_EDICION")> _
    Public Property FL_MONO_EDICION() As Boolean
        Get
            Return FL_MONO_EDICION_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_EDICION_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_ISBN")> _
    Public Property FL_MONO_ISBN() As Boolean
        Get
            Return FL_MONO_ISBN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_ISBN_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_ISSN")> _
    Public Property FL_MONO_ISSN() As Boolean
        Get
            Return FL_MONO_ISSN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_ISSN_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_NOTAS_GENERALES")> _
    Public Property FL_MONO_NOTAS_GENERALES() As Boolean
        Get
            Return FL_MONO_NOTAS_GENERALES_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_NOTAS_GENERALES_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_RESUMEN")> _
    Public Property FL_MONO_RESUMEN() As Boolean
        Get
            Return FL_MONO_RESUMEN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_RESUMEN_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_TITULO")> _
    Public Property FL_MONO_TITULO() As Boolean
        Get
            Return FL_MONO_RESUMEN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_RESUMEN_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_AUTOR")> _
    Public Property FL_MONO_AUTOR() As Boolean
        Get
            Return FL_MONO_AUTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_AUTOR_
        End Set
    End Property
    <DataMember(Name:="FL_MONO_TIPO_DE_MATERIAL")> _
    Public Property FL_MONO_TIPO_DE_MATERIAL() As Boolean
        Get
            Return FL_MONO_TIPO_DE_MATERIAL_
        End Get
        Set(ByVal value As Boolean)
            value = FL_MONO_TIPO_DE_MATERIAL_
        End Set
    End Property

    <DataMember(Name:="FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO")> _
    Public Property FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO() As Boolean
        Get
            Return FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_ENCABEZADO_TITULO_MONOGRAFICO_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO")> _
    Public Property FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO() As Boolean
        Get
            Return FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_ENCABEZADO_AUTOR_MONOGRAFICO_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO")> _
    Public Property FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO() As Boolean
        Get
            Return FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_ENCABEZADO_SIGNATURA_MONOGRAFICO_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_PAGINAS")> _
    Public Property FL_ANALIT_MONO_PAGINAS() As Boolean
        Get
            Return FL_ANALIT_MONO_PAGINAS_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_PAGINAS_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_DESCRIPTOR")> _
    Public Property FL_ANALIT_MONO_DESCRIPTOR() As Boolean
        Get
            Return FL_ANALIT_MONO_DESCRIPTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_DESCRIPTOR_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_RESUMEN")> _
    Public Property FL_ANALIT_MONO_RESUMEN() As Boolean
        Get
            Return FL_ANALIT_MONO_RESUMEN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_RESUMEN_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_TITULO")> _
    Public Property FL_ANALIT_MONO_TITULO() As Boolean
        Get
            Return FL_ANALIT_MONO_TITULO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_TITULO_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_MONO_AUTOR")> _
    Public Property FL_ANALIT_MONO_AUTOR() As Boolean
        Get
            Return FL_ANALIT_MONO_AUTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_MONO_AUTOR_
        End Set
    End Property

    <DataMember(Name:="FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION")> _
    Public Property FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION() As Boolean
        Get
            Return FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_ENCABEZADO_TITULO_PUBLICACION_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION")> _
    Public Property FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION() As Boolean
        Get
            Return FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_ENCABEZADO_LUGAR_PUBLICACION_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION")> _
    Public Property FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION() As Boolean
        Get
            Return FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_ENCABEZADO_PERIODICIDAD_PUBLICACION_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_TITULO")> _
    Public Property FL_ANALIT_PUBLI_TITULO() As Boolean
        Get
            Return FL_ANALIT_PUBLI_TITULO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_TITULO_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_PAGINAS")> _
    Public Property FL_ANALIT_PUBLI_PAGINAS() As Boolean
        Get
            Return FL_ANALIT_PUBLI_PAGINAS_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_PAGINAS_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_DESCRIPTOR")> _
    Public Property FL_ANALIT_PUBLI_DESCRIPTOR() As Boolean
        Get
            Return FL_ANALIT_PUBLI_DESCRIPTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_DESCRIPTOR_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_RESUMEN")> _
    Public Property FL_ANALIT_PUBLI_RESUMEN() As Boolean
        Get
            Return FL_ANALIT_PUBLI_RESUMEN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_RESUMEN_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_AUTOR")> _
    Public Property FL_ANALIT_PUBLI_AUTOR() As Boolean
        Get
            Return FL_ANALIT_PUBLI_AUTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_AUTOR_
        End Set
    End Property
    <DataMember(Name:="FL_ANALIT_PUBLI_ADQUISICION")> _
    Public Property FL_ANALIT_PUBLI_ADQUISICION() As Boolean
        Get
            Return FL_ANALIT_PUBLI_ADQUISICION_
        End Get
        Set(ByVal value As Boolean)
            value = FL_ANALIT_PUBLI_ADQUISICION_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_EDITORIAL")> _
    Public Property FL_PUBL_EDITORIAL() As Boolean
        Get
            Return FL_PUBL_EDITORIAL_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_EDITORIAL_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_DESCRIPTOR")> _
    Public Property FL_PUBL_DESCRIPTOR() As Boolean
        Get
            Return FL_PUBL_DESCRIPTOR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_DESCRIPTOR_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_ISSN")> _
    Public Property FL_PUBL_ISSN() As Boolean
        Get
            Return FL_PUBL_ISSN_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_ISSN_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_LUGAR")> _
    Public Property FL_PUBL_LUGAR() As Boolean
        Get
            Return FL_PUBL_LUGAR_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_LUGAR_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_TITULO")> _
    Public Property FL_PUBL_TITULO() As Boolean
        Get
            Return FL_PUBL_TITULO_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_TITULO_
        End Set
    End Property
    <DataMember(Name:="FL_PUBL_PERIODICIDAD")> _
    Public Property FL_PUBL_PERIODICIDAD() As Boolean
        Get
            Return FL_PUBL_PERIODICIDAD_
        End Get
        Set(ByVal value As Boolean)
            value = FL_PUBL_PERIODICIDAD
        End Set
    End Property


End Class