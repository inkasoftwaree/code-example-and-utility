Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_USUARIO
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 16/06/2011
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
 Public Class BE_USUARIO
    Inherits BE_BASE
#Region "Atributos"
    Private TX_NOMBRE_ As String
    Private TX_INICIALES_ As String
    Private TX_APELLIDO_ As String
    Private TX_NOM_PRINCIPAL_ As String
    Private TX_POSTAL_ As String
    Private TX_EMAIL_PERSONAL_ As String
    Private TX_DIRECCION_PERSONAL_ As String
    Private TX_TITULO_ As String
    Private TX_TELEFONO_PERSONAL_ As String
    Private TX_TELEFONO_OFICINA_ As String
    Private TX_CELULAR_ As String
    Private TX_FAX_ As String
    Private TX_EMAIL_ As String
    Private TX_URL_ As String
    Private TX_RUTA_DOMINIO_ As String
    Private FE_BLOQUEO_ As String
    Private FE_EXPIRACION_ As String
    Private FE_ULTIMO_ACCESO_ As String
    Private FE_ULTIMO_CAMBIO_CLAVE_ As String
    Private FE_ULTIMA_SALIDA_ As String
    Private TX_NAT_GUID_USUARIO_ As String
    Private FE_INGRESO_ As String
    Private FE_EDICION_ As String
    Private NU_LOGEADAS_ As Integer
    Private NU_CLAVES_INCORRECTAS_ As Integer
    Private TX_DESCRIPCION_ As String
    Private TX_NAME_ As String
    Private TX_USUARIO_ As String
    Private ID_TIPO_USUARIO_ As String
    Private ID_USUARIO_ As Integer
    Private ID_SEXO_ As String
    Private ID_CONTRATO_ As Integer
    Private ID_ESTADO_CIVIL_ As Integer
    Private ID_CARGO_ As Integer
    Private TX_DNI_ As String
    Private TX_NAT_GUID_UNI_ORGANIZACIONAL_ As String
    Private ID_PROFESION_ As Integer
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FIRSTNAME
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_NOMBRE")> _
    Public Property TX_NOMBRE() As String
        Get
            Return TX_NOMBRE_
        End Get
        Set(ByVal Value As String)
            TX_NOMBRE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_MIDDLEINITIAL
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_INICIALES() As String
        Get
            Return TX_INICIALES_
        End Get
        Set(ByVal Value As String)
            TX_INICIALES_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_LASTNAME
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_APELLIDO() As String
        Get
            Return TX_APELLIDO_
        End Get
        Set(ByVal Value As String)
            TX_APELLIDO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_USERPRINCIPALNAME
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NOM_PRINCIPAL() As String
        Get
            Return TX_NOM_PRINCIPAL_
        End Get
        Set(ByVal Value As String)
            TX_NOM_PRINCIPAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_POSTALADDRESS
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_POSTAL() As String
        Get
            Return TX_POSTAL_
        End Get
        Set(ByVal Value As String)
            TX_POSTAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_MAILINGADDRESS
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_EMAIL_PERSONAL() As String
        Get
            Return TX_EMAIL_PERSONAL_
        End Get
        Set(ByVal Value As String)
            TX_EMAIL_PERSONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_RESIDENTIALADDRESS
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DIRECCION_PERSONAL() As String
        Get
            Return TX_DIRECCION_PERSONAL_
        End Get
        Set(ByVal Value As String)
            TX_DIRECCION_PERSONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_TITLE
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_TITULO() As String
        Get
            Return TX_TITULO_
        End Get
        Set(ByVal Value As String)
            TX_TITULO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_HOMEPHONE
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_TELEFONO_PERSONAL() As String
        Get
            Return TX_TELEFONO_PERSONAL_
        End Get
        Set(ByVal Value As String)
            TX_TELEFONO_PERSONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_OFFICEPHONE
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_TELEFONO_OFICINA() As String
        Get
            Return TX_TELEFONO_OFICINA_
        End Get
        Set(ByVal Value As String)
            TX_TELEFONO_OFICINA_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_MOBILE
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_CELULAR() As String
        Get
            Return TX_CELULAR_
        End Get
        Set(ByVal Value As String)
            TX_CELULAR_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FAX
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_FAX() As String
        Get
            Return TX_FAX_
        End Get
        Set(ByVal Value As String)
            TX_FAX_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_EMAIL
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_EMAIL() As String
        Get
            Return TX_EMAIL_
        End Get
        Set(ByVal Value As String)
            TX_EMAIL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_URL
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_URL() As String
        Get
            Return TX_URL_
        End Get
        Set(ByVal Value As String)
            TX_URL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_DISTINGUISHEDNAME
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_RUTA_DOMINIO() As String
        Get
            Return TX_RUTA_DOMINIO_
        End Get
        Set(ByVal Value As String)
            TX_RUTA_DOMINIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FECHA_BLOQUEO_DE_CUENTA
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_BLOQUEO() As String
        Get
            Return FE_BLOQUEO_
        End Get
        Set(ByVal Value As String)
            FE_BLOQUEO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FECHA_EXPIRACION_DE_CUENTA
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_EXPIRACION() As String
        Get
            Return FE_EXPIRACION_
        End Get
        Set(ByVal Value As String)
            FE_EXPIRACION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FECHA_ULTIMO_INGRESO
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_ULTIMO_ACCESO() As String
        Get
            Return FE_ULTIMO_ACCESO_
        End Get
        Set(ByVal Value As String)
            FE_ULTIMO_ACCESO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FECHA_ULTIMO_CAMBIO_DE_CLAV
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_ULTIMO_CAMBIO_CLAVE() As String
        Get
            Return FE_ULTIMO_CAMBIO_CLAVE_
        End Get
        Set(ByVal Value As String)
            FE_ULTIMO_CAMBIO_CLAVE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_FECHA_ULTIMO_SALIDA
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_ULTIMA_SALIDA() As String
        Get
            Return FE_ULTIMA_SALIDA_
        End Get
        Set(ByVal Value As String)
            FE_ULTIMA_SALIDA_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' TX_NATIVE_GUID
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAT_GUID_USUARIO() As String
        Get
            Return TX_NAT_GUID_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_INGRESO() As String
        Get
            Return FE_INGRESO_
        End Get
        Set(ByVal Value As String)
            FE_INGRESO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_EDICION() As String
        Get
            Return FE_EDICION_
        End Get
        Set(ByVal Value As String)
            FE_EDICION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NU_LOGEADAS() As Integer
        Get
            Return NU_LOGEADAS_
        End Get
        Set(ByVal Value As Integer)
            NU_LOGEADAS_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NU_CLAVES_INCORRECTAS() As Integer
        Get
            Return NU_CLAVES_INCORRECTAS_
        End Get
        Set(ByVal Value As Integer)
            NU_CLAVES_INCORRECTAS_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DESCRIPCION() As String
        Get
            Return TX_DESCRIPCION_
        End Get
        Set(ByVal Value As String)
            TX_DESCRIPCION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAME() As String
        Get
            Return TX_NAME_
        End Get
        Set(ByVal Value As String)
            TX_NAME_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_USUARIO() As String
        Get
            Return TX_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_TIPO_USUARIO() As String
        Get
            Return ID_TIPO_USUARIO_
        End Get
        Set(ByVal Value As String)
            ID_TIPO_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="ID_USUARIO")> _
    Public Property ID_USUARIO() As Integer
        Get
            Return ID_USUARIO_
        End Get
        Set(ByVal Value As Integer)
            ID_USUARIO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_SEXO() As String
        Get
            Return ID_SEXO_
        End Get
        Set(ByVal Value As String)
            ID_SEXO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_CONTRATO() As Integer
        Get
            Return ID_CONTRATO_
        End Get
        Set(ByVal Value As Integer)
            ID_CONTRATO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_ESTADO_CIVIL() As Integer
        Get
            Return ID_ESTADO_CIVIL_
        End Get
        Set(ByVal Value As Integer)
            ID_ESTADO_CIVIL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_CARGO() As Integer
        Get
            Return ID_CARGO_
        End Get
        Set(ByVal Value As Integer)
            ID_CARGO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DNI() As String
        Get
            Return TX_DNI_
        End Get
        Set(ByVal Value As String)
            TX_DNI_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAT_GUID_UNI_ORGANIZACIONAL() As String
        Get
            Return TX_NAT_GUID_UNI_ORGANIZACIONAL_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_UNI_ORGANIZACIONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_PROFESION() As Integer
        Get
            Return ID_PROFESION_
        End Get
        Set(ByVal Value As Integer)
            ID_PROFESION_ = Value
        End Set
    End Property
#End Region
    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        GRUPOS_COL_ = New List(Of BE_GRUPO)
    End Sub
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class
Partial Public Class BE_USUARIO
    Private FL_CUENTA_ACTIVA_ As Boolean
    Private GRUPOS_COL_ As List(Of BE_GRUPO)
    Private TX_CLAVE_ As String
    Private ID_UNI_ORGANIZACIONAL_ As Integer
    Private ID_GRUPO_ As Integer
    Private TX_GRUPO_ As String
    Public Property TX_GRUPO() As String
        Get
            Return TX_GRUPO_
        End Get
        Set(ByVal value As String)
            TX_GRUPO_ = value
        End Set
    End Property
    Public Property ID_GRUPO() As Integer
        Get
            Return ID_GRUPO_
        End Get
        Set(ByVal value As Integer)
            ID_GRUPO_ = value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_UNI_ORGANIZACIONAL")> _
    Public Property ID_UNI_ORGANIZACIONAL() As Integer
        Get
            Return ID_UNI_ORGANIZACIONAL_
        End Get
        Set(ByVal value As Integer)
            ID_UNI_ORGANIZACIONAL_ = value
        End Set
    End Property
    Public Property TX_CLAVE() As String
        Get
            Return TX_CLAVE_
        End Get
        Set(ByVal value As String)
            TX_CLAVE_ = value
        End Set
    End Property
    Public Property FL_CUENTA_ACTIVA() As Boolean
        Get
            Return FL_CUENTA_ACTIVA_
        End Get
        Set(ByVal value As Boolean)
            FL_CUENTA_ACTIVA_ = value
        End Set
    End Property
    Public Property GRUPOS_COL() As List(Of BE_GRUPO)
        Get
            Return GRUPOS_COL_
        End Get
        Set(ByVal value As List(Of BE_GRUPO))
            GRUPOS_COL_ = value
        End Set
    End Property
End Class