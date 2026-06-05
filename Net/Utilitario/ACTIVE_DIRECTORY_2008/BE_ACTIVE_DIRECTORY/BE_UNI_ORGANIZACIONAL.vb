Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_UNI_ORGANIZACIONAL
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
Partial Public Class BE_UNI_ORGANIZACIONAL
    Inherits BE_BASE
#Region "Atributos"
    Private ID_NIVEL_ As Integer
    Private TX_NOMBRE_ As String
    Private TX_NAT_GUID_UNI_ORGANIZACIONAL_ As String
    Private TX_RUTA_DOMINIO_ As String
    Private TX_DESCRIPCION_ As String
    Private TX_NAT_GUID_PADRE_ As String
    Private TX_SIGLA_ As String
    Private ID_UNI_ORGANIZACIONAL_ As Integer
    Private TX_RUTA_UNIDAD_ORGANIZACIONAL_ As String
#End Region
#Region "Propiedades"

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/08/2012
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_RUTA_UNIDAD_ORGANIZACIONAL() As String
        Get
            Return TX_RUTA_UNIDAD_ORGANIZACIONAL_
        End Get
        Set(ByVal Value As String)
            TX_RUTA_UNIDAD_ORGANIZACIONAL_ = Value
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
    Public Property ID_NIVEL() As Integer
        Get
            Return ID_NIVEL_
        End Get
        Set(ByVal Value As Integer)
            ID_NIVEL_ = Value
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
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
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
    Public Property TX_NAT_GUID_PADRE() As String
        Get
            Return TX_NAT_GUID_PADRE_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_PADRE_ = Value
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
    Public Property TX_SIGLA() As String
        Get
            Return TX_SIGLA_
        End Get
        Set(ByVal Value As String)
            TX_SIGLA_ = Value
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
    Public Property ID_UNI_ORGANIZACIONAL() As Integer
        Get
            Return ID_UNI_ORGANIZACIONAL_
        End Get
        Set(ByVal Value As Integer)
            ID_UNI_ORGANIZACIONAL_ = Value
        End Set
    End Property
#End Region
    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class

