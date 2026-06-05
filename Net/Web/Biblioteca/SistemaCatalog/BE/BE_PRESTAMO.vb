Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Runtime.Serialization
Imports System.Reflection
Imports JNE.UTILITARIO.Funciones

''' -----------------------------------------------------------------------------
''' Project	 : BE
''' Class	 : BE_PRESTAMO
'''
''' -----------------------------------------------------------------------------
''' <summary>
''' 
''' </summary>
''' <remarks>
''' </remarks>
''' <history>
''' 	[Jonatan Abregu Chalco]	Created 07/04/2009
''' </history>
''' -----------------------------------------------------------------------------
<Serializable()> _
<DataContract()> _
Public Class BE_PRESTAMO
    Inherits BE_BASE
#Region "Atributos"
    Private ID_TIPO_PRESTAMO_ As Integer
    Private FE_PRESTAMO_ As String
    Private QT_PRESTAMOS_ACTIVOS_ As Integer
    Private COL_PRESTAMO_DETALLE_ As List(Of BE.BE_PRESTAMO_DETALLE)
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    Public Property COL_PRESTAMO_DETALLE() As List(Of BE.BE_PRESTAMO_DETALLE)
        Get
            Return COL_PRESTAMO_DETALLE_
        End Get
        Set(ByVal Value As List(Of BE.BE_PRESTAMO_DETALLE))
            COL_PRESTAMO_DETALLE_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="QT_PRESTAMOS_ACTIVOS")> _
    Public Property QT_PRESTAMOS_ACTIVOS() As Integer
        Get
            Return QT_PRESTAMOS_ACTIVOS_
        End Get
        Set(ByVal Value As Integer)
            QT_PRESTAMOS_ACTIVOS_ = Value
        End Set
    End Property

    ''' -----------------------------------------------------------------------------
    ''' <summary>
    ''' 
    ''' </summary>
    ''' <value></value>
    ''' <remarks></remarks>
    ''' <history>
    ''' 	[Jonatan Abregu Chalco]	Created	16/05/2011
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="FE_PRESTAMO")> _
    Public Property FE_PRESTAMO() As String
        Get
            Return FE_PRESTAMO_
        End Get
        Set(ByVal Value As String)
            FE_PRESTAMO_ = Value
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
    ''' 	[Jonatan Abregu Chalco]	Created	15/04/2009
    ''' </history>
    ''' -----------------------------------------------------------------------------
    <DataMember(EmitDefaultValue:=False, Name:="ID_TIPO_PRESTAMO")> _
    Public Property ID_TIPO_PRESTAMO() As Integer
        Get
            Return ID_TIPO_PRESTAMO_
        End Get
        Set(ByVal Value As Integer)
            ID_TIPO_PRESTAMO_ = Value
        End Set
    End Property

#End Region
    Public Overloads Sub Dispose()

        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        COL_PRESTAMO_DETALLE_ = New List(Of BE.BE_PRESTAMO_DETALLE)
    End Sub
End Class