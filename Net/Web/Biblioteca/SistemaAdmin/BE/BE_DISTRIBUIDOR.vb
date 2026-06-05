Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_DISTRIBUIDOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 03/04/2009
''' </history>
''' -----------------------------------------------------------------------------
''' 
<Serializable()> _
<DataContract()> _
Public Class BE_DISTRIBUIDOR
    Inherits BE_BASE
#Region "Atributos"
    Private ID_DISTRIBUIDOR_ As Integer
    Private TX_DISTRIBUIDOR_ As String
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
    ''' Nombre del Pais
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="ID_DISTRIBUIDOR")> _
    Public Property ID_DISTRIBUIDOR() As Integer
        Get
            Return ID_DISTRIBUIDOR_
        End Get
        Set(ByVal Value As Integer)
            ID_DISTRIBUIDOR_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_DISTRIBUIDOR")> _
    Public Property TX_DISTRIBUIDOR() As String
        Get
            Return TX_DISTRIBUIDOR_
        End Get
        Set(ByVal Value As String)
            TX_DISTRIBUIDOR_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	03/04/2009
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
    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class