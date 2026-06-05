Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_EDITORIAL
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' Editorial
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 27/03/2009
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
Public Class BE_EDITORIAL
    Inherits BE_BASE
#Region "Atributos"
    Private ID_EDITORIAL_ As Integer
    Private TX_DIRECCION_ As String
    Private TX_URL_ As String
    Private ID_PAIS_ As Integer
    Private TX_PAIS_ As String
    Private TX_CIUDAD_ As String
    Private TX_COMENTARIO_ As String

#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre del País
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_PAIS() As String
        Get
            Return TX_PAIS_
        End Get
        Set(ByVal Value As String)
            TX_PAIS_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="ID_EDITORIAL")> _
    Public Property ID_EDITORIAL() As Integer
        Get
            Return ID_EDITORIAL_
        End Get
        Set(ByVal Value As Integer)
            ID_EDITORIAL_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Dirección
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DIRECCION() As String
        Get
            Return TX_DIRECCION_
        End Get
        Set(ByVal Value As String)
            TX_DIRECCION_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' URL WEB
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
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
    ''' País
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_PAIS() As Integer
        Get
            Return ID_PAIS_
        End Get
        Set(ByVal Value As Integer)
            ID_PAIS_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' CIudad
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_CIUDAD() As String
        Get
            Return TX_CIUDAD_
        End Get
        Set(ByVal Value As String)
            TX_CIUDAD_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Comentario
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	27/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_COMENTARIO() As String
        Get
            Return TX_COMENTARIO_
        End Get
        Set(ByVal Value As String)
            TX_COMENTARIO_ = Value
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