Option Strict On
Option Explicit On
''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_SEGUIMIENTO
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
Partial Public Class BE_SEGUIMIENTO
    Inherits BE_BASE
#Region "Atributos"
    Private ID_SEGUIMIENTO_ As Integer
    Private NU_ORDEN_COMPRA_ As Integer
    Private NU_MONTO_ As Double
    Private FE_ORDEN_COMPRA_ As String

    Private TX_DOCUMENTO_ As String
    Private FE_DOCUMENTO_ As String

    Private FE_DOCUMENTO_INI_ As String
    Private FE_DOCUMENTO_FIN_ As String

    Private TX_OBSERVACION_ As String
    Private ID_DISTRIBUIDOR_ As Integer
    Private ID_EDITORIAL_ As Integer
    Private TX_FACTURA_ As String
    Private FE_FACTURA_ As String
    Private FL_CAJA_CHICA_ As String
    Private ID_TIPO_DOCUMENTO_ As Integer
    Private TX_DISTRIBUIDOR_ As String
    Private QT_SEGUIMIENTO_DETALLE_ As Integer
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
    ''' 	[Jonatan Abregu Chalco]	Created	27/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_TIPO_DOCUMENTO() As Integer
        Get
            Return ID_TIPO_DOCUMENTO_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_DOCUMENTO_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	27/06/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FL_CAJA_CHICA() As String
        Get
            Return FL_CAJA_CHICA_
        End Get
        Set(ByVal Value As String)
            FL_CAJA_CHICA_ = Value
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
    Public Property QT_SEGUIMIENTO_DETALLE() As Integer
        Get
            Return QT_SEGUIMIENTO_DETALLE_
        End Get
        Set(ByVal Value As Integer)
            QT_SEGUIMIENTO_DETALLE_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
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
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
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
    Public Property FE_FACTURA() As String
        Get
            Return FE_FACTURA_
        End Get
        Set(ByVal Value As String)
            FE_FACTURA_ = Value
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
    Public Property TX_OBSERVACION() As String
        Get
            Return TX_OBSERVACION_
        End Get
        Set(ByVal Value As String)
            TX_OBSERVACION_ = Value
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
    Public Property FE_DOCUMENTO_FIN() As String
        Get
            Return FE_DOCUMENTO_FIN_
        End Get
        Set(ByVal Value As String)
            FE_DOCUMENTO_FIN_ = Value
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
    Public Property FE_DOCUMENTO_INI() As String
        Get
            Return FE_DOCUMENTO_INI_
        End Get
        Set(ByVal Value As String)
            FE_DOCUMENTO_INI_ = Value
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
    ''' Número de orden de compra
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NU_ORDEN_COMPRA() As Integer
        Get
            Return NU_ORDEN_COMPRA_
        End Get
        Set(ByVal Value As Integer)
            NU_ORDEN_COMPRA_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Costo
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property NU_MONTO() As Double
        Get
            Return NU_MONTO_
        End Get
        Set(ByVal Value As Double)
            NU_MONTO_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Fecha de orden de compra
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property FE_ORDEN_COMPRA() As String
        Get
            Return FE_ORDEN_COMPRA_
        End Get
        Set(ByVal Value As String)
            FE_ORDEN_COMPRA_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Codigo de la Editorial
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	24/03/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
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
    ''' Memoradum de pedido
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
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Fecha Documento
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
#End Region

    Public Overloads Sub Dispose()
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub

    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
    End Sub
End Class

