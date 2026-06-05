Option Strict On
Option Explicit On
Imports System.Runtime.Serialization
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_FUENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 15/08/2011
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
Public Class BE_FUENTE
    Inherits BE_BASE
#Region "Atributos"
    Private ID_FUENTE_ As Integer
    Private TX_FUENTE_ As String
    Private ID_TIPO_FUENTE_ As Integer
    Private TX_URL_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>PRIMARY KEY   </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/08/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="value")> _
    Public Property ID_FUENTE() As Integer
        Get
            Return ID_FUENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_FUENTE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/08/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_TIPO_FUENTE")> _
    Public ReadOnly Property TX_TIPO_FUENTE() As String
        Get
            If ID_TIPO_FUENTE_.Equals(1) Then
                Return "Periodico"
            ElseIf ID_TIPO_FUENTE_.Equals(2) Then
                Return "Internet"
            Else
                Return ""
            End If
        End Get
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/08/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="label")> _
    Public Property TX_FUENTE() As String
        Get
            Return TX_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_FUENTE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/08/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="ID_TIPO_FUENTE")> _
    Public Property ID_TIPO_FUENTE() As Integer
        Get
            Return ID_TIPO_FUENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_FUENTE_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/08/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="TX_URL")> _
    Public Property TX_URL() As String
        Get
            Return TX_URL_
        End Get
        Set(ByVal Value As String)
            TX_URL_ = Value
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