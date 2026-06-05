Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_GRUPO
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
Public Class BE_GRUPO
    Inherits BE_BASE
#Region "Atributos"
    Private TX_NOMBRE_ As String
    Private TX_NOMBRE_VISTA_ As String
    Private TX_RUTA_DOMINIO_ As String
    Private TX_DESCRIPCION_ As String
    Private TX_NAT_GUID_GRUPO_ As String
    Private ID_GRUPO_ As Integer
#End Region
#Region "Propiedades"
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
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NOMBRE_VISTA() As String
        Get
            Return TX_NOMBRE_VISTA_
        End Get
        Set(ByVal Value As String)
            TX_NOMBRE_VISTA_ = Value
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
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_NAT_GUID_GRUPO() As String
        Get
            Return TX_NAT_GUID_GRUPO_
        End Get
        Set(ByVal Value As String)
            TX_NAT_GUID_GRUPO_ = Value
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
    Public Property ID_GRUPO() As Integer
        Get
            Return ID_GRUPO_
        End Get
        Set(ByVal Value As Integer)
            ID_GRUPO_ = Value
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