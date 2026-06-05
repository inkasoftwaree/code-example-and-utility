Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_CARATULA
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 24/04/2009
''' </history>
''' -----------------------------------------------------------------------------
Partial Public Class BE_CARATULA
    'Inherits BE_BASE
#Region "Atributos"
    Private ID_CARATULA_ As Integer
    Private ID_MATERIAL_ As Integer
    Private ID_TIPO_ARCHIVO_ As Integer
    Private BL_ARCHIVO_ As Byte()
    Private TX_FORMATO_ As String
    Private TX_NOMBRE_ARCHIVO_ As String

#End Region
#Region "Propiedades"
 
    Public Property ID_CARATULA() As Integer
        Get
            Return ID_CARATULA_
        End Get
        Set(ByVal Value As Integer)
            ID_CARATULA_ = Value
        End Set
    End Property
    Public Property ID_TIPO_ARCHIVO() As Integer
        Get
            Return ID_TIPO_ARCHIVO_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_ARCHIVO_ = Value
        End Set
    End Property

    Public Property ID_MATERIAL() As Integer
        Get
            Return ID_MATERIAL_
        End Get
        Set(ByVal Value As Integer)
            ID_MATERIAL_ = Value
        End Set
    End Property

    Public Property TX_FORMATO() As String
        Get
            Return TX_FORMATO_
        End Get
        Set(ByVal Value As String)
            TX_FORMATO_ = Value
        End Set
    End Property

    Public Property TX_NOMBRE_ARCHIVO() As String
        Get
            Return TX_NOMBRE_ARCHIVO_
        End Get
        Set(ByVal Value As String)
            TX_NOMBRE_ARCHIVO_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property BL_ARCHIVO() As Byte()
        Get
            Return BL_ARCHIVO_
        End Get
        Set(ByVal Value As Byte())
            BL_ARCHIVO_ = Value
        End Set
    End Property
#End Region

    'Public Overloads Sub Dispose()
    '    MyBase.Finalize()
    '    ' MyBase.Dispose()
    'End Sub

    'Public Sub New()
    '    'BL_IMAGEN_ = New Byte() {}
    'End Sub
End Class
Partial Class BE_CARATULA
    Private ID_EST_REG_ As Integer
    Private FL_EXISTE_ As Boolean
    Private TX_TIPO_ARCHIVO_ As String
    Public Property TX_TIPO_ARCHIVO() As String
        Get
            Return TX_TIPO_ARCHIVO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_ARCHIVO_ = Value
        End Set
    End Property
    Public Property ID_EST_REG() As Integer
        Get
            Return ID_EST_REG_
        End Get
        Set(ByVal Value As Integer)
            ID_EST_REG_ = Value
        End Set
    End Property
    Public Property FL_EXISTE() As Boolean
        Get
            Return FL_EXISTE_
        End Get
        Set(ByVal Value As Boolean)
            FL_EXISTE_ = Value
        End Set
    End Property

    Public Sub New()
        FL_EXISTE_ = False
    End Sub
End Class