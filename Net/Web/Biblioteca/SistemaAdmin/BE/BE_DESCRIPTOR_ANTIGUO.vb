Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_DESCRIPTOR_ANTIGUO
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
Public Class BE_DESCRIPTOR_ANTIGUO
    Inherits BE_BASE
#Region "Atributos"
    Private ID_DESCRIPTOR_ANTIGUO_ As Integer
    Private TX_DESCRIPTOR_ANTIGUO_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Codigo del descriptor antiguo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_DESCRIPTOR_ANTIGUO() As Integer
        Get
            Return ID_DESCRIPTOR_ANTIGUO_
        End Get
        Set(ByVal Value As Integer)
            ID_DESCRIPTOR_ANTIGUO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Descriptor antiguo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	15/01/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DESCRIPTOR_ANTIGUO() As String
        Get
            Return TX_DESCRIPTOR_ANTIGUO_
        End Get
        Set(ByVal Value As String)
            TX_DESCRIPTOR_ANTIGUO_ = Value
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