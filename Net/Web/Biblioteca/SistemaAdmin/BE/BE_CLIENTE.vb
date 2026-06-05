Option Strict On
Option Explicit On
Imports System.Runtime.Serialization

''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_CLIENTE
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' Ingreso de Clientes
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 07/04/2010
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
Public Class BE_CLIENTE
    Inherits BE_BASE
#Region "Atributos"
    Private ID_TIPO_CLIENTE_ As Integer
    Private ID_AREA_ As Integer
 
    Private FE_NACIMIENTO_ As String
    Private TX_EMAIL_ As String
    Private TX_TELEFONO_PERSONAL_ As String
    Private TX_MOVIL_PERSONAL_ As String
    Private TX_DIRECCION_ As String
    Private ID_IDENTIDAD_ As String
    Private TX_USUARIO_ As String
    Private TX_AREA_ As String
    Private TX_CLAVE_ As String
#End Region
#Region "Propiedades"
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Clave de Usuario
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	05/05/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_CLAVE() As String
        Get
            Return TX_CLAVE_
        End Get
        Set(ByVal Value As String)
            TX_CLAVE_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Descripcion del Area del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_AREA() As String
        Get
            Return TX_AREA_
        End Get
        Set(ByVal Value As String)
            TX_AREA_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Tipo de Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public ReadOnly Property TX_TIPO_CLIENTE() As String
        Get
            If ID_TIPO_CLIENTE_.Equals(1) Then
                Return "Interno"
            ElseIf ID_TIPO_CLIENTE_.Equals(2) Then
                Return "Externo"
            Else
                Return ""
            End If
        End Get
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Area del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_AREA() As Integer
        Get
            Return ID_AREA_
        End Get
        Set(ByVal Value As Integer)
            ID_AREA_ = Value
        End Set
    End Property
    
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Tipo de Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_TIPO_CLIENTE() As Integer
        Get
            Return ID_TIPO_CLIENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_CLIENTE_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Fecha de Nacimiento del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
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
    ''' Correo electronico del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_EMAIL() As String
        Get
            Return TX_EMAIL_
        End Get
        Set(ByVal Value As String)
            TX_EMAIL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Teléfono personal del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_TELEFONO_PERSONAL() As String
        Get
            Return TX_TELEFONO_PERSONAL_
        End Get
        Set(ByVal Value As String)
            TX_TELEFONO_PERSONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Teléfono Celular del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_MOVIL_PERSONAL() As String
        Get
            Return TX_MOVIL_PERSONAL_
        End Get
        Set(ByVal Value As String)
            TX_MOVIL_PERSONAL_ = Value
        End Set
    End Property
    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' Dirección del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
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
    ''' DNI del Cliente
    ''' </summary>
    ''' <value></value>
    ''' <remarks>
    ''' </remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property ID_IDENTIDAD() As String
        Get
            Return ID_IDENTIDAD_
        End Get
        Set(ByVal Value As String)
            ID_IDENTIDAD_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	07/04/2010
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property TX_USUARIO() As String
        Get
            Return TX_USUARIO_
        End Get
        Set(ByVal Value As String)
            TX_USUARIO_ = Value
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