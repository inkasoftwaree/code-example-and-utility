Option Strict On
Option Explicit On
Imports System.Collections.Generic
Imports System.Runtime.Serialization
<Serializable()> _
<DataContract()> _
Partial Public Class BE_MATERIAL
    Inherits BE_BASE
    Private SIG_TX_PREFIJO_ As String
    Private SIG_FG_COLECCION_ As String
    Private SIG_TX_CLASIFICACION_ As String
    Private SIG_TX_NOTACION_INTERNA_ As String
    Private SIG_TX_NUM_EDICION_ As String
    Private SIG_TX_ANO_ As String

    Private DES_TX_TOMO_ As String
    Private DES_ID_TIPO_MEDIO_ As Integer
    Private DES_TX_PAGINA_ As String


    Private PIE_TX_ANO_ As String
    Private PIE_ID_EDITORIAL_ As Integer

    Private SER_TX_SUBSERIE_ As String
    Private SER_TX_NOM_COLECCION_ As String

    Private TX_RESUMEN_ As String
    Private TX_EDICION_ As String
    Private TX_NOTACION_GENERAL_ As String

    Private TX_ISBN_ As String


    Private ID_PERIODICIDAD_ As Integer
    Private FE_PUBLICACION_ As String
    Private PUB_PERIODICA_ID_EDITOR_ As Integer


    Private TX_TIPO_MEDIO_ As String
    Private QT_ADQUISICIONES_ As Integer

    Private ID_FUENTE_ As Integer
    Private ID_SECCION_ As Integer
    Private NU_PAGINA_INICIAL_ As Integer
    Private NU_PAGINA_FINAL_ As Integer
    Private TX_URL_ As String
    Private ADQUISICIONES_ As List(Of BE_ADQUISICION)
    Private MATERIAL_AUTOR_ As List(Of BE_MATERIAL_AUTOR)
    Private MATERIAL_IDIOMA_ As List(Of BE_MATERIAL_IDIOMA)
    Private MATERIAL_DESCRIPTOR_ As List(Of BE_MATERIAL_DESCRIPTOR)
    Private FUENTE_ As BE_FUENTE

    Public Property TX_URL() As String
        Get
            Return TX_URL_
        End Get
        Set(ByVal Value As String)
            TX_URL_ = Value
        End Set
    End Property

    Property FUENTE() As BE_FUENTE
        Get
            Return FUENTE_
        End Get
        Set(ByVal Value As BE_FUENTE)
            FUENTE_ = Value
        End Set
    End Property

    Property NU_PAGINA_FINAL() As Integer
        Get
            Return NU_PAGINA_FINAL_
        End Get
        Set(ByVal Value As Integer)
            NU_PAGINA_FINAL_ = Value
        End Set
    End Property

    Property NU_PAGINA_INICIAL() As Integer
        Get
            Return NU_PAGINA_INICIAL_
        End Get
        Set(ByVal Value As Integer)
            NU_PAGINA_INICIAL_ = Value
        End Set
    End Property
    Public Property ID_SECCION() As Integer
        Get
            Return ID_SECCION_
        End Get
        Set(ByVal Value As Integer)
            ID_SECCION_ = Value
        End Set
    End Property
    Public Property ID_FUENTE() As Integer
        Get
            Return ID_FUENTE_
        End Get
        Set(ByVal Value As Integer)
            ID_FUENTE_ = Value
        End Set
    End Property

    Public Property QT_ADQUISICIONES() As Integer
        Get
            Return QT_ADQUISICIONES_
        End Get
        Set(ByVal Value As Integer)
            QT_ADQUISICIONES_ = Value
        End Set
    End Property


    Property MATERIAL_DESCRIPTOR() As List(Of BE.BE_MATERIAL_DESCRIPTOR)
        Get
            Return MATERIAL_DESCRIPTOR_
        End Get
        Set(ByVal Value As List(Of BE.BE_MATERIAL_DESCRIPTOR))
            MATERIAL_DESCRIPTOR_ = Value
        End Set
    End Property



    Property PUB_PERIODICA_ID_EDITOR() As Integer
        Get
            Return PUB_PERIODICA_ID_EDITOR_
        End Get
        Set(ByVal Value As Integer)
            PUB_PERIODICA_ID_EDITOR_ = Value
        End Set
    End Property


    Property MATERIAL_IDIOMA() As List(Of BE.BE_MATERIAL_IDIOMA)
        Get
            Return MATERIAL_IDIOMA_
        End Get
        Set(ByVal Value As List(Of BE.BE_MATERIAL_IDIOMA))
            MATERIAL_IDIOMA_ = Value
        End Set
    End Property

    Property MATERIAL_AUTOR() As List(Of BE.BE_MATERIAL_AUTOR)
        Get
            Return MATERIAL_AUTOR_
        End Get
        Set(ByVal Value As List(Of BE.BE_MATERIAL_AUTOR))
            MATERIAL_AUTOR_ = Value
        End Set
    End Property
    Property ADQUISICIONES() As List(Of BE.BE_ADQUISICION)
        Get
            Return ADQUISICIONES_
        End Get
        Set(ByVal Value As List(Of BE.BE_ADQUISICION))
            ADQUISICIONES_ = Value
        End Set
    End Property

#Region " Descripciones"


    Property TX_TIPO_MEDIO() As String
        Get
            Return TX_TIPO_MEDIO_
        End Get
        Set(ByVal Value As String)
            TX_TIPO_MEDIO_ = Value
        End Set
    End Property



#End Region

    Property SIG_FG_COLECCION() As String
        Get
            Return SIG_FG_COLECCION_
        End Get
        Set(ByVal Value As String)
            SIG_FG_COLECCION_ = Value
        End Set
    End Property
    Property SIG_TX_CLASIFICACION() As String
        Get
            Return SIG_TX_CLASIFICACION_
        End Get
        Set(ByVal Value As String)
            SIG_TX_CLASIFICACION_ = Value
        End Set
    End Property
    Property SIG_TX_PREFIJO() As String
        Get
            Return SIG_TX_PREFIJO_
        End Get
        Set(ByVal Value As String)
            SIG_TX_PREFIJO_ = Value
        End Set
    End Property
    Property SIG_TX_NOTACION_INTERNA() As String
        Get
            Return SIG_TX_NOTACION_INTERNA_
        End Get
        Set(ByVal Value As String)
            SIG_TX_NOTACION_INTERNA_ = Value
        End Set
    End Property
    Property SIG_TX_NUM_EDICION() As String
        Get
            Return SIG_TX_NUM_EDICION_
        End Get
        Set(ByVal Value As String)
            SIG_TX_NUM_EDICION_ = Value
        End Set
    End Property
    Property SIG_TX_ANO() As String
        Get
            Return SIG_TX_ANO_
        End Get
        Set(ByVal Value As String)
            SIG_TX_ANO_ = Value
        End Set
    End Property
    Property TX_EDICION() As String
        Get
            Return TX_EDICION_
        End Get
        Set(ByVal Value As String)
            TX_EDICION_ = Value
        End Set
    End Property
    Property DES_TX_PAGINA() As String
        Get
            Return DES_TX_PAGINA_
        End Get
        Set(ByVal Value As String)
            DES_TX_PAGINA_ = Value
        End Set
    End Property
    Property DES_TX_TOMO() As String
        Get
            Return DES_TX_TOMO_
        End Get
        Set(ByVal Value As String)
            DES_TX_TOMO_ = Value
        End Set
    End Property
    Property DES_ID_TIPO_MEDIO() As Integer
        Get
            Return DES_ID_TIPO_MEDIO_
        End Get
        Set(ByVal Value As Integer)
            DES_ID_TIPO_MEDIO_ = Value
        End Set
    End Property

    Property PIE_ID_EDITORIAL() As Integer
        Get
            Return PIE_ID_EDITORIAL_
        End Get
        Set(ByVal Value As Integer)
            PIE_ID_EDITORIAL_ = Value
        End Set
    End Property
    Property PIE_TX_ANO() As String
        Get
            Return PIE_TX_ANO_
        End Get
        Set(ByVal Value As String)
            PIE_TX_ANO_ = Value
        End Set
    End Property
    Property SER_TX_NOM_COLECCION() As String
        Get
            Return SER_TX_NOM_COLECCION_
        End Get
        Set(ByVal Value As String)
            SER_TX_NOM_COLECCION_ = Value
        End Set
    End Property
    Property TX_NOTACION_GENERAL() As String
        Get
            Return TX_NOTACION_GENERAL_
        End Get
        Set(ByVal Value As String)
            TX_NOTACION_GENERAL_ = Value
        End Set
    End Property
    Property SER_TX_SUBSERIE() As String
        Get
            Return SER_TX_SUBSERIE_
        End Get
        Set(ByVal Value As String)
            SER_TX_SUBSERIE_ = Value
        End Set
    End Property
    Property TX_ISBN() As String
        Get
            Return TX_ISBN_
        End Get
        Set(ByVal Value As String)
            TX_ISBN_ = Value
        End Set
    End Property


    Property ID_PERIODICIDAD() As Integer
        Get
            Return ID_PERIODICIDAD_
        End Get
        Set(ByVal Value As Integer)
            ID_PERIODICIDAD_ = Value
        End Set
    End Property
    Property FE_PUBLICACION() As String
        Get
            Return FE_PUBLICACION_
        End Get
        Set(ByVal Value As String)
            FE_PUBLICACION_ = Value
        End Set
    End Property
    Public Overloads Sub Dispose()
        ADQUISICIONES_.Clear()
        ADQUISICIONES_ = Nothing
        MATERIAL_AUTOR_.Clear()
        MATERIAL_AUTOR_ = Nothing
        MATERIAL_IDIOMA_.Clear()
        MATERIAL_IDIOMA_ = Nothing
        MATERIAL_DESCRIPTOR_.Clear()
        MATERIAL_DESCRIPTOR_ = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub


    Public Sub New(Optional ByVal FL_INICIALIZAR_ As Boolean = False)
        pInicializa(FL_INICIALIZAR_)
        ADQUISICIONES_ = New List(Of BE.BE_ADQUISICION)
        MATERIAL_AUTOR_ = New List(Of BE.BE_MATERIAL_AUTOR)
        MATERIAL_IDIOMA_ = New List(Of BE.BE_MATERIAL_IDIOMA)
        MATERIAL_DESCRIPTOR_ = New List(Of BE.BE_MATERIAL_DESCRIPTOR)
    End Sub
End Class
Partial Public Class BE_MATERIAL
    Private PIE_TX_EDITORIAL_ As String
    Private TX_SECCION_ As String
    Private TX_FUENTE_ As String
    Private TX_URL_FUENTE_ As String
    Private FL_VER_ADQUISICIONES_ As Boolean
    <DataMember(EmitDefaultValue:=False, Name:="FL_VER_ADQUISICIONES")> _
    Public Property FL_VER_ADQUISICIONES() As Boolean
        Get
            Return FL_VER_ADQUISICIONES_
        End Get
        Set(ByVal Value As Boolean)
            FL_VER_ADQUISICIONES_ = Value
        End Set
    End Property
    Public Property TX_URL_FUENTE() As String
        Get
            Return TX_URL_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_URL_FUENTE_ = Value
        End Set
    End Property
    Public Property PIE_TX_EDITORIAL() As String
        Get
            Return PIE_TX_EDITORIAL_
        End Get
        Set(ByVal Value As String)
            PIE_TX_EDITORIAL_ = Value
        End Set
    End Property
    Public Property TX_FUENTE() As String
        Get
            Return TX_FUENTE_
        End Get
        Set(ByVal Value As String)
            TX_FUENTE_ = Value
        End Set
    End Property
    Public Property TX_SECCION() As String
        Get
            Return TX_SECCION_
        End Get
        Set(ByVal Value As String)
            TX_SECCION_ = Value
        End Set
    End Property
End Class