Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_AUTOR
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 15/01/2010
''' </history>
''' -----------------------------------------------------------------------------
''' 
<Serializable()> _
<DataContract()> _
Public Class BE_AUTOR
    Inherits BE_BASE
#Region "Atributos"
    Private TX_AUTOR_ As String
    Private ID_TIPO_AUTOR_ As Integer
    Private QT_MATERIALES_ As Integer
    Private TX_URL_ As String
    Private TX_COMENTARIO_ As String
    Private FE_NACIMIENTO_ As String
    Private ID_AUTOR_REF_ As Integer
    Private TX_FUENTE_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Tipo de Autor
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property QT_MATERIALES() As Integer
        Get
            Return QT_MATERIALES_
        End Get
        Set(ByVal Value As Integer)
            QT_MATERIALES_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Tipo de Autor
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public ReadOnly Property TX_TIPO_AUTOR() As String
        Get
            If ID_TIPO_AUTOR_.Equals(1) Then
                Return "Persona"
            ElseIf ID_TIPO_AUTOR_.Equals(1) Then
                Return "Entidad"
            Else
                Return ""
            End If
        End Get
       
    End Property


    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Nombre del Autor
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_AUTOR")> _
    Public Property TX_AUTOR() As String
        Get
            Return TX_AUTOR_
        End Get
        Set(ByVal Value As String)
            TX_AUTOR_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Tipo de Autor
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_TIPO_AUTOR() As Integer
        Get
            Return ID_TIPO_AUTOR_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_AUTOR_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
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
    ''' Comentario
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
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
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Fecha de nacimiento
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_NACIMIENTO() As String
        Get
            Return FE_NACIMIENTO_
        End Get
        Set(ByVal Value As String)
            FE_NACIMIENTO_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_AUTOR_REF() As Integer
        Get
            Return ID_AUTOR_REF_
        End Get
        Set(ByVal Value As Integer)
            ID_AUTOR_REF_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_FUENTE() As String
        Get
            Return TX_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_FUENTE_ = Value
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