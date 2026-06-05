Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
Imports System.Reflection
Imports UTILITARIO.Funciones
<Serializable()> _
<DataContract()> _
Public MustInherit Class BE_BASE
    Implements IDisposable
    Private ID_EST_REG_ As Integer
    Private TX_CODIGO_ As String
 
    Private FL_ENCONTRADO_ As Boolean
    Private ID_MATERIAL_ As Integer
    Private ID_ANALITICO_ As Integer
    Private ID_UBICACION_ As Integer
    Private ID_TIPO_MATERIAL_ As Integer
    Private TX_TIPO_MATERIAL_ As String
    Private TX_TITULO_ANALITICO_ As String
    Private TX_TITULO_MATERIAL_ As String
    Private TX_AUTOR_MATERIAL_ As String
    Private TX_AUTOR_ANALITICO_ As String
    Private ID_MATERIAL_INICIAL_ As Integer
    Private ID_MATERIAL_FINAL_ As Integer
    Private ID_CLIENTE_ As Integer
    Private FE_INICIAL_ As String
    Private FE_FINAL_ As String
    Private FE_CRE_ As String
    Private TX_RESUMEN_ As String
    Private TX_DESCRIPTOR_ As String
    Private TX_TODOS_ As String
    Private ID_AUTOR_ As Integer
    Private ID_DESCRIPTOR_ As Integer
    Private ID_PRESTAMO_ As Integer
    Private ID_ADQUISICION_ As Integer
    Private TX_PERIODICIDAD_ As String
    Private TX_IDIOMA_ As String
    Private TX_TIPO_ANALITICO_ As String
    Private TX_SIGNATURA_BUSQUEDA_ As String
    Private NU_PAGINA_ As Integer

    Private TX_NOMBRE_ As String
    Private TX_APELLIDO_P_ As String
    Private TX_APELLIDO_M_ As String

    Private FE_DEVOLUCION_ As String
    Private FE_DEVOLUCION_EFECTIVA_ As String
    Private FE_RESERVA_ As String
    Private NU_ADQUISICION_ As Integer
    Private TX_VOLUMEN_ As String
    Private TX_PERIODO_ As String
    Private TX_ANO_ As String
    Private TX_UBICACION_ As String
    Private TX_FORMA_ADQUISICION_ As String
    Private FE_ADQUISICION_ As String
    Private TX_EDITORIAL_ As String
    Private PIE_TX_CIUDAD_ As String
    Private TX_ISSN_ As String
    Private PUB_PERIODICA_TX_EDITOR_ As String
    Private ID_FORMA_ADQUISICION_ As Integer
    Private TX_TIPO_DOCUMENTO_ As String

  
    Property TX_FORMA_ADQUISICION() As String
        Get
            Return TX_FORMA_ADQUISICION_
        End Get
        Set(ByVal Value As String)
            TX_FORMA_ADQUISICION_ = Value
        End Set
    End Property

    Property ID_FORMA_ADQUISICION() As Integer
        Get
            Return ID_FORMA_ADQUISICION_
        End Get
        Set(ByVal Value As Integer)
            ID_FORMA_ADQUISICION_ = Value
        End Set
    End Property

    Property TX_TIPO_DOCUMENTO() As String
        Get
            Return TX_TIPO_DOCUMENTO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_DOCUMENTO_ = Value
        End Set
    End Property
    Property TX_ISSN() As String
        Get
            Return TX_ISSN_
        End Get
        Set(ByVal Value As String)
            TX_ISSN_ = Value
        End Set
    End Property
    Property PUB_PERIODICA_TX_EDITOR() As String
        Get
            Return PUB_PERIODICA_TX_EDITOR_
        End Get
        Set(ByVal Value As String)
            PUB_PERIODICA_TX_EDITOR_ = Value
        End Set
    End Property
    Property PIE_TX_CIUDAD() As String
        Get
            Return PIE_TX_CIUDAD_
        End Get
        Set(ByVal Value As String)
            PIE_TX_CIUDAD_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Editorial
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_EDITORIAL")> _
    Public Property TX_EDITORIAL() As String
        Get
            Return TX_EDITORIAL_
        End Get
        Set(ByVal Value As String)
            TX_EDITORIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_CLIENTE")> _
    Public Property ID_CLIENTE() As Integer
        Get
            Return ID_CLIENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_CLIENTE_ = Value
        End Set
    End Property

    <DataMember(EmitDefaultValue:=False, Name:="NU_PAGINA")> _
    Property NU_PAGINA() As Integer
        Get
            Return NU_PAGINA_
        End Get
        Set(ByVal Value As Integer)
            NU_PAGINA_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_SIGNATURA_BUSQUEDA")> _
    Public Property TX_SIGNATURA_BUSQUEDA() As String
        Get
            Return TX_SIGNATURA_BUSQUEDA_
        End Get
        Set(ByVal Value As String)
            TX_SIGNATURA_BUSQUEDA_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_PRESTAMO")> _
    Public Property ID_PRESTAMO() As Integer
        Get
            Return ID_PRESTAMO_
        End Get
        Set(ByVal Value As Integer)
            ID_PRESTAMO_ = Value
        End Set
    End Property
    Property TX_TIPO_ANALITICO() As String
        Get
            Return TX_TIPO_ANALITICO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_ANALITICO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="FE_CRE")> _
    Property FE_CRE() As String
        Get
            Return FE_CRE_
        End Get
        Set(ByVal Value As String)
            FE_CRE_ = Value
        End Set
    End Property
    Property TX_CODIGO() As String
        Get
            Return TX_CODIGO_
        End Get
        Set(ByVal Value As String)
            TX_CODIGO_ = Value
        End Set
    End Property

    Property TX_PERIODICIDAD() As String
        Get
            Return TX_PERIODICIDAD_
        End Get
        Set(ByVal Value As String)
            TX_PERIODICIDAD_ = Value
        End Set
    End Property
    Property TX_IDIOMA() As String
        Get
            Return TX_IDIOMA_
        End Get
        Set(ByVal Value As String)
            TX_IDIOMA_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_ADQUISICION")> _
    Property ID_ADQUISICION() As Integer
        Get
            Return ID_ADQUISICION_
        End Get
        Set(ByVal Value As Integer)
            ID_ADQUISICION_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_DESCRIPTOR")> _
    Public Property ID_DESCRIPTOR() As Integer
        Get
            Return ID_DESCRIPTOR_
        End Get
        Set(ByVal Value As Integer)
            ID_DESCRIPTOR_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_AUTOR")> _
    Public Property ID_AUTOR() As Integer
        Get
            Return ID_AUTOR_
        End Get
        Set(ByVal Value As Integer)
            ID_AUTOR_ = Value
        End Set
    End Property
 
    <DataMember(EmitDefaultValue:=False, Name:="FE_FINAL")> _
    Public Property FE_FINAL() As String
        Get
            Return FE_FINAL_
        End Get
        Set(ByVal Value As String)
            FE_FINAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="FE_INICIAL")> _
    Public Property FE_INICIAL() As String
        Get
            Return FE_INICIAL_
        End Get
        Set(ByVal Value As String)
            FE_INICIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_MATERIAL_FINAL")> _
    Public Property ID_MATERIAL_FINAL() As Integer
        Get
            Return ID_MATERIAL_FINAL_
        End Get
        Set(ByVal Value As Integer)
            ID_MATERIAL_FINAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_MATERIAL_INICIAL")> _
    Public Property ID_MATERIAL_INICIAL() As Integer
        Get
            Return ID_MATERIAL_INICIAL_
        End Get
        Set(ByVal Value As Integer)
            ID_MATERIAL_INICIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_AUTOR_MATERIAL")> _
    Public Property TX_AUTOR_MATERIAL() As String
        Get
            Return TX_AUTOR_MATERIAL_
        End Get
        Set(ByVal Value As String)
            TX_AUTOR_MATERIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_AUTOR_ANALITICO")> _
    Public Property TX_AUTOR_ANALITICO() As String
        Get
            Return TX_AUTOR_ANALITICO_
        End Get
        Set(ByVal Value As String)
            TX_AUTOR_ANALITICO_ = Value
        End Set
    End Property
    Property TX_TODOS() As String
        Get
            Return TX_TODOS_
        End Get
        Set(ByVal Value As String)
            TX_TODOS_ = Value
        End Set
    End Property
    Property ID_UBICACION() As Integer
        Get
            Return ID_UBICACION_
        End Get
        Set(ByVal Value As Integer)
            ID_UBICACION_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_DESCRIPTOR")> _
    Property TX_DESCRIPTOR() As String
        Get
            Return TX_DESCRIPTOR_
        End Get
        Set(ByVal Value As String)
            TX_DESCRIPTOR_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_TITULO_MATERIAL")> _
    Public Property TX_TITULO_MATERIAL() As String
        Get
            Return TX_TITULO_MATERIAL_
        End Get
        Set(ByVal Value As String)
            TX_TITULO_MATERIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_TITULO_ANALITICO")> _
    Public Property TX_TITULO_ANALITICO() As String
        Get
            Return TX_TITULO_ANALITICO_
        End Get
        Set(ByVal Value As String)
            TX_TITULO_ANALITICO_ = Value
        End Set
    End Property
    Property TX_RESUMEN() As String
        Get
            Return TX_RESUMEN_
        End Get
        Set(ByVal Value As String)
            TX_RESUMEN_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_TIPO_MATERIAL")> _
    Property TX_TIPO_MATERIAL() As String
        Get
            Return TX_TIPO_MATERIAL_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_MATERIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_TIPO_MATERIAL")> _
    Public Property ID_TIPO_MATERIAL() As Integer
        Get
            Return ID_TIPO_MATERIAL_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_MATERIAL_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_ANALITICO")> _
    Property ID_ANALITICO() As Integer
        Get
            Return ID_ANALITICO_
        End Get
        Set(ByVal Value As Integer)
            ID_ANALITICO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_MATERIAL")> _
    Property ID_MATERIAL() As Integer
        Get
            Return ID_MATERIAL_
        End Get
        Set(ByVal Value As Integer)
            ID_MATERIAL_ = Value
        End Set
    End Property
    Property FL_ENCONTRADO() As Boolean
        Get
            Return FL_ENCONTRADO_
        End Get
        Set(ByVal Value As Boolean)
            FL_ENCONTRADO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="ID_EST_REG")> _
    Property ID_EST_REG() As Integer
        Get
            Return ID_EST_REG_
        End Get
        Set(ByVal Value As Integer)
            ID_EST_REG_ = Value
        End Set
    End Property
 
   
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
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
    ''' Apellido Paterno del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_APELLIDO_P")> _
    Public Property TX_APELLIDO_P() As String
        Get
            Return TX_APELLIDO_P_
        End Get
        Set(ByVal Value As String)
            TX_APELLIDO_P_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Apellido Materno del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_APELLIDO_M")> _
    Public Property TX_APELLIDO_M() As String
        Get
            Return TX_APELLIDO_M_
        End Get
        Set(ByVal Value As String)
            TX_APELLIDO_M_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/05/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="FE_DEVOLUCION")> _
    Public Property FE_DEVOLUCION() As String
        Get
            Return FE_DEVOLUCION_
        End Get
        Set(ByVal Value As String)
            FE_DEVOLUCION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/05/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_DEVOLUCION_EFECTIVA() As String
        Get
            Return FE_DEVOLUCION_EFECTIVA_
        End Get
        Set(ByVal Value As String)
            FE_DEVOLUCION_EFECTIVA_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/05/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_RESERVA() As String
        Get
            Return FE_RESERVA_
        End Get
        Set(ByVal Value As String)
            FE_RESERVA_ = Value
        End Set
    End Property

    <DataMember(EmitDefaultValue:=False, Name:="NU_ADQUISICION")> _
 Property NU_ADQUISICION() As Integer
        Get
            Return NU_ADQUISICION_
        End Get
        Set(ByVal Value As Integer)
            NU_ADQUISICION_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_UBICACION")> _
  Property TX_UBICACION() As String
        Get
            Return TX_UBICACION_
        End Get
        Set(ByVal Value As String)
            TX_UBICACION_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_PERIODO")> _
   Property TX_PERIODO() As String
        Get
            Return TX_PERIODO_
        End Get
        Set(ByVal Value As String)
            TX_PERIODO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_ANO")> _
    Property TX_ANO() As String
        Get
            Return TX_ANO_
        End Get
        Set(ByVal Value As String)
            TX_ANO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_VOLUMEN")> _
    Property TX_VOLUMEN() As String
        Get
            Return TX_VOLUMEN_
        End Get
        Set(ByVal Value As String)
            TX_VOLUMEN_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="FE_ADQUISICION")> _
    Property FE_ADQUISICION() As String
        Get
            Return FE_ADQUISICION_
        End Get
        Set(ByVal Value As String)
            FE_ADQUISICION_ = Value
        End Set
    End Property


    Private disposedValue As Boolean = False        ' Para detectar llamadas redundantes
    ' IDisposable
    Protected Overridable Sub Dispose(ByVal disposing As Boolean)
        If Not Me.disposedValue Then
            If disposing Then
                ' TODO: Liberar otro estado (objetos administrados).
            End If
            pDestruyeVariables(Me)
        End If
        Me.disposedValue = True
    End Sub
#Region " IDisposable Support "
    ' Visual Basic agregó este código para implementar correctamente el modelo descartable.
    Public Sub Dispose() Implements IDisposable.Dispose
        ' No cambie este código. Coloque el código de limpieza en Dispose (ByVal que se dispone como Boolean).
        Dispose(True)
        GC.SuppressFinalize(Me)
    End Sub
#End Region

    Public Sub pInicializa(ByVal FL_INICIALIZAR_ As Boolean)
        If FL_INICIALIZAR_ = True Then
            pInicializaVariables(Me)
        End If
    End Sub
    Public Shared Function MEE() As BE_SESSION
        Dim BE_SESSION As New BE_SESSION
        If Not SESION_CEDIE Is Nothing Then
            Return fDesSerializar(Of BE_SESSION)(BE_SESSION, SESION_CEDIE)
        End If
        Return BE_SESSION
    End Function
    Public Shared Property SESION_CEDIE() As String
        Get
            Return Dame_Texto(System.Web.HttpContext.Current.Session.Item("SESION_CEDIE"))
        End Get
        Set(ByVal value As String)
            System.Web.HttpContext.Current.Session.Item("SESION_CEDIE") = value
        End Set
    End Property
End Class


<Serializable()> _
<DataContract()> _
  Public Class BE_SESSION
    Private ID_USUARIO_ As Integer
    Private TX_USUARIO_ As String
    Private TX_NOMBRE_TRABAJADOR_ As String
    Private TX_TIPO_USUARIO_ As String
    'Private ID_GRUPO_ As Integer
    'Private TX_GRUPO_ As String
    'Private ID_AREA_ As Integer
    'Private TX_AREA_ As String
    'Private ID_MODULO_ As Integer

    <DataMember(EmitDefaultValue:=False, Name:="ID_USUARIO")> _
Public Property ID_USUARIO() As Integer
        Get
            Return 1
        End Get
        Set(ByVal Value As Integer)
            ID_USUARIO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_USUARIO")> _
   Public Property TX_USUARIO() As String
        Get
            Return "admin"
        End Get
        Set(ByVal Value As String)
            TX_USUARIO_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_NOMBRE_TRABAJADOR")> _
Public Property TX_NOMBRE_TRABAJADOR() As String
        Get
            Return "Biblioteca"
        End Get
        Set(ByVal Value As String)
            TX_NOMBRE_TRABAJADOR_ = Value
        End Set
    End Property
    <DataMember(EmitDefaultValue:=False, Name:="TX_TIPO_USUARIO")> _
  Public Property TX_TIPO_USUARIO() As String
        Get
            Return "Ädministrador"
        End Get
        Set(ByVal Value As String)
            TX_TIPO_USUARIO_ = Value
        End Set
    End Property
    '  <DataMember(EmitDefaultValue:=False, Name:="ID_GRUPO")> _
    'Public Property ID_GRUPO() As Integer
    '      Get
    '          Return ID_GRUPO_
    '      End Get
    '      Set(ByVal Value As Integer)
    '          ID_GRUPO_ = Value
    '      End Set
    '  End Property
    '<DataMember(EmitDefaultValue:=False, Name:="TX_GRUPO")> _
    'Public Property TX_GRUPO() As String
    '    Get
    '        Return TX_GRUPO_
    '    End Get
    '    Set(ByVal Value As String)
    '        TX_GRUPO_ = Value
    '    End Set
    'End Property
    '<DataMember(EmitDefaultValue:=False, Name:="ID_AREA")> _
    'Public Property ID_AREA() As Integer
    '    Get
    '        Return ID_AREA_
    '    End Get
    '    Set(ByVal Value As Integer)
    '        ID_AREA_ = Value
    '    End Set
    'End Property
    '    <DataMember(EmitDefaultValue:=False, Name:="TX_AREA")> _
    'Public Property TX_AREA() As String
    '        Get
    '            Return TX_AREA_
    '        End Get
    '        Set(ByVal Value As String)
    '            TX_AREA_ = Value
    '        End Set
    '    End Property
    ' <DataMember(EmitDefaultValue:=False, Name:="ID_MODULO")> _
    'Public Property ID_MODULO() As Integer
    '     Get
    '         Return ID_MODULO_
    '     End Get
    '     Set(ByVal Value As Integer)
    '         ID_MODULO_ = Value
    '     End Set
    ' End Property


    Public Sub New()
        'ID_MODULO_ = 84
    End Sub
End Class