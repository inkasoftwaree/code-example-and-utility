Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_SEGUIMIENTO_DETALLE
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 24/03/2009
''' </history>
''' -----------------------------------------------------------------------------
Partial Public Class BE_SEGUIMIENTO_DETALLE
    Inherits BE_BASE
#Region "Atributos"

    Private ID_SEGUIMIENTO_ As Integer
    Private NU_CANTIDAD_ORDENADA_ As Integer
    Private MATERIAL_ As BE.BE_MATERIAL
    Private QT_ADQUISICIONES_RECIBIDAS_ As Integer
#End Region
#Region "Propiedades"

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property QT_ADQUISICIONES_RECIBIDAS() As Integer
        Get
            Return QT_ADQUISICIONES_RECIBIDAS_
        End Get
        Set(ByVal Value As Integer)
            QT_ADQUISICIONES_RECIBIDAS_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property MATERIAL() As BE.BE_MATERIAL
        Get
            Return MATERIAL_
        End Get
        Set(ByVal Value As BE.BE_MATERIAL)
            MATERIAL_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_SEGUIMIENTO() As Integer
        Get
            Return ID_SEGUIMIENTO_
        End Get
        Set(ByVal Value As Integer)
            ID_SEGUIMIENTO_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Cantidad ordenada
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NU_CANTIDAD_ORDENADA() As Integer
        Get
            Return NU_CANTIDAD_ORDENADA_
        End Get
        Set(ByVal Value As Integer)
            NU_CANTIDAD_ORDENADA_ = Value
        End Set
    End Property
#End Region
    Public Overloads Sub Dispose()
        MATERIAL_.Dispose()
        MATERIAL_ = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        MATERIAL_ = New BE.BE_MATERIAL(FL_INICIALIZAR_)
    End Sub
End Class

Partial Public Class BE_SEGUIMIENTO_DETALLE
    Inherits BE_BASE
#Region "Atributos"
    Private TX_DOCUMENTO_ As String
    Private FE_DOCUMENTO_ As String
    Private TX_FACTURA_ As String
    Private FE_FACTURA_ As String
#End Region
#Region "Propiedades"
    Public Property FE_FACTURA() As String
        Get
            Return FE_FACTURA_
        End Get
        Set(ByVal Value As String)
            FE_FACTURA_ = Value
        End Set
    End Property
    Public Property TX_FACTURA() As String
        Get
            Return TX_FACTURA_
        End Get
        Set(ByVal Value As String)
            TX_FACTURA_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_DOCUMENTO() As String
        Get
            Return FE_DOCUMENTO_
        End Get
        Set(ByVal Value As String)
            FE_DOCUMENTO_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_DOCUMENTO() As String
        Get
            Return TX_DOCUMENTO_
        End Get
        Set(ByVal Value As String)
            TX_DOCUMENTO_ = Value
        End Set
    End Property


#End Region
   
End Class