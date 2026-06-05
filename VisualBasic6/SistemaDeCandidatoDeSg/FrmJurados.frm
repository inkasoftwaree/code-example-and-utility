VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmJurados 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Jurados"
   ClientHeight    =   6045
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   8145
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmJurados.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6045
   ScaleWidth      =   8145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   890
      Left            =   75
      TabIndex        =   27
      Top             =   5100
      Width           =   7980
      Begin VB.CommandButton CmdSale 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   7350
         Picture         =   "FrmJurados.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   44
         ToolTipText     =   "Salir del Formulario"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdBusca 
         Appearance      =   0  'Flat
         Caption         =   "&Busc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3075
         Picture         =   "FrmJurados.frx":0FD4
         Style           =   1  'Graphical
         TabIndex        =   43
         ToolTipText     =   "Seleccionar Ubicacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&dita"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   675
         Picture         =   "FrmJurados.frx":1C9E
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Editar Cabecera del Expediente"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdIntegrantes 
         Appearance      =   0  'Flat
         Caption         =   "Integ"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3675
         Picture         =   "FrmJurados.frx":2968
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Integrantes del Jurado Electoral Especial"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdProvincias 
         Appearance      =   0  'Flat
         Caption         =   "Circu"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   4275
         Picture         =   "FrmJurados.frx":3632
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Ver Circunscripciones"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "D&elet"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   2475
         Picture         =   "FrmJurados.frx":3D9C
         Style           =   1  'Graphical
         TabIndex        =   35
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar registro"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1275
         Picture         =   "FrmJurados.frx":4FFE
         Style           =   1  'Graphical
         TabIndex        =   34
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   75
         Picture         =   "FrmJurados.frx":6260
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Grabar registro"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orde"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1875
         Picture         =   "FrmJurados.frx":74C2
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Buscar registro"
         Top             =   75
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   3
         Left            =   6825
         Picture         =   "FrmJurados.frx":8724
         Style           =   1  'Graphical
         TabIndex        =   31
         TabStop         =   0   'False
         ToolTipText     =   "Ultimo Registro Registro"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   2
         Left            =   6300
         Picture         =   "FrmJurados.frx":8E6E
         Style           =   1  'Graphical
         TabIndex        =   30
         TabStop         =   0   'False
         ToolTipText     =   "Siguiente Registro"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   1
         Left            =   5775
         Picture         =   "FrmJurados.frx":95DE
         Style           =   1  'Graphical
         TabIndex        =   29
         TabStop         =   0   'False
         ToolTipText     =   "Anterior Registros"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdNavegar 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   0
         Left            =   5250
         Picture         =   "FrmJurados.frx":9D56
         Style           =   1  'Graphical
         TabIndex        =   28
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   225
         Width           =   450
      End
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4500
      Picture         =   "FrmJurados.frx":A4A7
      Style           =   1  'Graphical
      TabIndex        =   10
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   915
      Width           =   50
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2025
      Picture         =   "FrmJurados.frx":A5F1
      Style           =   1  'Graphical
      TabIndex        =   8
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   915
      Width           =   50
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   75
      Picture         =   "FrmJurados.frx":A73B
      Style           =   1  'Graphical
      TabIndex        =   6
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   915
      Width           =   50
   End
   Begin VB.TextBox TxtDireccion 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1125
      MaxLength       =   200
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   1350
      Width           =   6960
   End
   Begin VB.TextBox TxtTelefono2 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   6600
      MaxLength       =   15
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   225
      Width           =   1485
   End
   Begin VB.TextBox TxtTelefono1 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   5025
      MaxLength       =   15
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   225
      Width           =   1500
   End
   Begin VB.Frame FraOrdenar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   75
      TabIndex        =   16
      Top             =   6150
      Visible         =   0   'False
      Width           =   7980
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Nombre"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   210
         TabIndex        =   18
         Top             =   525
         Width           =   1710
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Codigo"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   0
         Left            =   225
         TabIndex        =   17
         Top             =   150
         Width           =   1260
      End
   End
   Begin VB.Frame FraBuscar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   75
      TabIndex        =   12
      Top             =   7080
      Visible         =   0   'False
      Width           =   7980
      Begin VB.CommandButton CmdCancelar 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   4800
         Picture         =   "FrmJurados.frx":A885
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Cancelar operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Region"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   2
         Left            =   150
         TabIndex        =   20
         Top             =   525
         Width           =   1125
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Codigo"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   0
         Left            =   150
         TabIndex        =   15
         Top             =   75
         Width           =   1200
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Nombre"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   150
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   1425
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1575
         MaxLength       =   150
         TabIndex        =   13
         Top             =   375
         Width           =   3135
      End
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   6450
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   6375
      Width           =   810
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   75
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   225
      Width           =   4875
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   3240
      Left            =   75
      TabIndex        =   19
      Top             =   1800
      Width           =   8040
      _ExtentX        =   14182
      _ExtentY        =   5715
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   14220028
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      RowDividerStyle =   1
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         SizeMode        =   1
         ScrollGroup     =   2
         Size            =   340
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&DIRECCIÓN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   75
      TabIndex        =   41
      Tag             =   "No"
      Top             =   1425
      Width           =   945
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "TELEFONO 2"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   6600
      TabIndex        =   40
      Top             =   0
      Width           =   1080
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "TELEFONO 1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5025
      TabIndex        =   39
      Top             =   0
      Width           =   1080
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   4500
      TabIndex        =   9
      Tag             =   "No"
      Top             =   615
      Width           =   945
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   2025
      TabIndex        =   7
      Tag             =   "No"
      Top             =   615
      Width           =   990
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "&REGIÓN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   75
      TabIndex        =   5
      Tag             =   "No"
      Top             =   615
      Width           =   750
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   4500
      TabIndex        =   26
      Tag             =   "Dato"
      Top             =   915
      Width           =   3570
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2025
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   915
      Width           =   2430
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   75
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   915
      Width           =   1905
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDDistrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   5775
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   615
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.Label LblIDProvincia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDProvincia"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3225
      TabIndex        =   22
      Tag             =   "Dato"
      Top             =   600
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   975
      TabIndex        =   21
      Tag             =   "Dato"
      Top             =   615
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label LblDato 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&NOMBRE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu mnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmJurados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Criterio As String
Private CODIGO As Double, NOMBRE  As String, TELEFONO1 As String, TELEFONO2 As String, CENTRAL As Byte
Private UBIGEO As String * 6, DIRECCION As String
Private Sub CmdBusca_Click()
  FraBuscar.Visible = True
  FraBotones.Visible = False
  FraOrdenar.Visible = False
  TxtBuscar.SetFocus
End Sub



Private Sub CmdCancelar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = True
End Sub

Private Sub CmdDistrito_Click()
   If Val(Trim(LblIDProvincia.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Distrito"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  TConsulta.IDD = Val(Trim(LblIDProvincia.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDDistrito.Caption = TConsulta.ID
     LblDistrito.Caption = TConsulta.NOMBRE
     LblDistrito.ToolTipText = TConsulta.NOMBRE
  End If
  
End Sub

Private Sub CmdEdita_Click()
  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.RecordCount = 0 Then Exit Sub
  Call MoverCursor
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
  CmdEdita.Enabled = False
  DataGrid1.Enabled = False
  Grabar = 2
End Sub
Private Sub CmdEliminar_Click()
 If Rs2.State = adStateClosed Then Exit Sub
 If Rs2.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
     CODIGO = 0 & Rs2!CODIGO
     sSql = "SELECT Organizacion.idjurado FROM Organizacion " & _
     "WHERE Organizacion.idjurado = ?"
     RsC.Source = SQLParams(sSql, CODIGO)
     RsC.Open

     If RsC.RecordCount > 0 Then
        MsgBox ("No se puede eliminar, esta enlazado")
        RsC.Close
        Exit Sub
     End If
     RsC.Close

     sSql = "DELETE FROM Jurados WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, Val(CODIGO))
     Cmd.Execute

     Call Actualizar
     If Rs2.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
End Sub






Private Sub CmdGrabar_Click()
  If Trim(TxtNombre.Text) = "" Then
     MsgBox ("Por favor ingrese el nombre del Jurado Electoral Especial")
     Exit Sub
  End If
 
  Call Variables

  If Grabar = 1 Then
     sSql = "INSERT INTO Jurados (ubigeo, nombre, telefono1, telefono2, direccion) " & _
     "VALUES ('?','?','?','?','?')"
     Cmd.CommandText = SQLParams(sSql, UBIGEO, NOMBRE, TELEFONO1, TELEFONO2, DIRECCION)
     Cmd.Execute
     
     If RsC.State = adStateOpen Then RsC.Close
     sSql = "SELECT SCOPE_IDENTITY() AS CODIGO"
     RsC.Source = sSql
     RsC.Open
     If RsC.RecordCount <> 0 Then
       CODIGO = "" & RsC!CODIGO
     End If
     RsC.Close
     TxtCodigo.Text = CODIGO
     
    ElseIf Grabar = 2 Then
     sSql = "UPDATE Jurados SET ubigeo = '?', nombre = '?', telefono1 = '?', telefono2 = '?', direccion = '?' WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, UBIGEO, NOMBRE, TELEFONO1, TELEFONO2, DIRECCION, CODIGO)
     Cmd.Execute
  End If
  
  Call Actualizar

  DataGrid1.Enabled = True
 
  Call PObj(Me, True, True)

 
  TxtCodigo.Locked = True

  TxtNombre.SetFocus
 
  Grabar = 1
 
  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)


  
  DataGrid1.Enabled = True


End Sub



Private Sub CmdIntegrantes_Click()
  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.RecordCount = 0 Then Exit Sub
  
  TConsulta.NOMBRE = "IntegranteJurado"
  TConsulta.ID = 0 & Rs2!CODIGO
  FrmPersonero.Show vbModal
  
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs2.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs2.MoveFirst
            Case 1: Rs2.Move -1
                    If Rs2.BOF = True Then Rs2.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 2: Rs2.Move 1
                    If Rs2.EOF = True Then Rs2.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 3: If Rs2.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs2.MoveLast
     End Select
  On Error GoTo 0
End Sub

Private Sub CmdProvincia_Click()
  If Val(Trim(LblIDRegion.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.NOMBRE
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
 End If

End Sub

Private Sub CmdProvincias_Click()
   Dim Msg As String
  If Rs2.State = adStateClosed Then Exit Sub
  If Rs2.RecordCount = 0 Then Exit Sub
 
   sSql = "SELECT region, provincia, distrito FROM Ubigeo WHERE idjurado = '?' " & _
   "ORDER BY region, provincia, distrito"
   PConsulta 0, SQLParams(sSql, Val(Trim(Rs2!IDREGION)))
         

    
   If RsC.RecordCount <> 0 Then
      RsC.MoveFirst
      Msg = "Circunscripciones : " & Chr(13)
      For i = 0 To RsC.RecordCount - 1
          Msg = Msg & " - " & RsC!REGION & "-" & RsC!PROVINCIA & "-" & RsC!DISTRITO & Chr(13)
          RsC.MoveNext
      Next i
      Resp = MsgBox(Msg, vbInformation)

     RsC.Close
   End If

End Sub

Private Sub CmdRegion_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Region"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDRegion.Caption = TConsulta.ID
     LblRegion.Caption = TConsulta.NOMBRE
          
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""

     
  End If
  
  
  
  
End Sub

Private Sub CmdRevertir_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call PObj(Me, True, True)
    TxtNombre.SetFocus
    DataGrid1.Enabled = True
    If Rs2.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
End Sub
Private Sub CmdSale_Click()
  Unload Me
End Sub

Private Sub CmdOrdenar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
  Grabar = 1
  Call PObj(Me, True, True)
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)

  Call Actualizar
  
  Me.Height = 6510
  

End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBusca.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If Grabar = 2 Then
     CmdBusca.Enabled = False
   Else
     CmdBusca.Enabled = True
  End If
  
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub

Private Sub Actualizar(Optional sCriterio As String = "")
  If Rs2.State = adStateOpen Then Rs2.Close
  sSql = "SELECT Jurados.codigo, Ubigeo.ubiregion as idregion, Ubigeo.ubiprovincia as idprovincia, " & _
  "Ubigeo.ubidistrito as iddistrito, Ubigeo.region as region,  Ubigeo.provincia as provincia, " & _
  "Ubigeo.distrito as distrito,  Jurados.nombre as nombre, " & _
  "Jurados.telefono1 as telefono1, Jurados.telefono2 as telefono2,  " & _
  "Jurados.direccion as direccion " & _
  "FROM Jurados LEFT JOIN Ubigeo ON Jurados.ubigeo = Ubigeo.ubigeo " & _
  " ? ORDER BY Jurados.nombre"
  Rs2.Source = SQLParams(sSql, sCriterio)
  Rs2.Open
  Set DataGrid1.DataSource = Rs2
  Call sGrid
End Sub

Private Sub sGrid()

    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Width = 0
    DataGrid1.Columns(2).Width = 0
    DataGrid1.Columns(3).Width = 0
    DataGrid1.Columns(4).Caption = "Region"
    DataGrid1.Columns(4).Width = 1300
    DataGrid1.Columns(5).Caption = "Provincia"
    DataGrid1.Columns(5).Width = 1500
    DataGrid1.Columns(6).Caption = "Distrito"
    DataGrid1.Columns(6).Width = 1500
    DataGrid1.Columns(7).Caption = "Jurado"
    DataGrid1.Columns(7).Width = 2900
    DataGrid1.Columns(8).Width = 0
    DataGrid1.Columns(9).Width = 0
    DataGrid1.Columns(10).Width = 0



End Sub

Private Sub Variables()

 CODIGO = Val(Trim(TxtCodigo.Text))
 NOMBRE = UCase(Trim(TxtNombre.Text))
 TELEFONO1 = Trim(TxtTelefono1.Text)
 TELEFONO2 = Trim(TxtTelefono2.Text)
   
 UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
 String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
 String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
  
 
 DIRECCION = UCase(PCaracter(Trim(TxtDireccion.Text)))

End Sub

Private Sub MoverCursor()
  If Rs2.EOF = True Or Rs2.BOF = True Then Exit Sub
  TxtCodigo.Text = "" & Rs2!CODIGO
  TxtNombre.Text = "" & Rs2!NOMBRE
  TxtTelefono1.Text = "" & Rs2!TELEFONO1
  TxtTelefono2.Text = "" & Rs2!TELEFONO2
  LblIDRegion.Caption = "" & Rs2!IDREGION
  LblRegion.Caption = "" & Rs2!REGION
  LblIDProvincia.Caption = "" & Rs2!IDPROVINCIA
  LblProvincia.Caption = "" & Rs2!PROVINCIA
  LblIDDistrito.Caption = "" & Rs2!IDDISTRITO
  LblDistrito.Caption = "" & Rs2!DISTRITO
  TxtDireccion.Text = "" & Rs2!DIRECCION
End Sub
Private Sub PosicionarControles()
  FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 50
  'FraNavegar.Move FraBotones.Left + FraBotones.Width + 100, FraBotones.Top
  FraBuscar.Move FraBotones.Left, FraBotones.Top
  FraOrdenar.Move FraBotones.Left, FraBotones.Top
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Grabar = 2 Then
     Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
     If Resp = vbYes Then
        If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGrabar_Click
       ElseIf Resp = vbCancel Then
        Cancel = True
        Exit Sub
     End If
  End If
  Call Cerrar
End Sub

Private Sub Form_Resize()
  Call PosicionarControles
End Sub

Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
        LblDistrito.ToolTipText = ""
    End If
End Sub

Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdProvincia_Click
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
 If Button = 1 Then
       CmdRegion_Click
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblRegion.Caption = ""
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub OptB_Click(Index As Integer)
  TxtBuscar.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  Campo = Switch(OptO(0).Value = True, Trim(Rs2(0).Name), OptO(1).Value = True, "jurado")
   
  Rs2.Sort = Campo
  
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  OptO(0).Value = False
  OptO(1).Value = False

End Sub



Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = 13 Then
    
     If OptB(0).Value = True Then Criterio = " WHERE Jurados.codigo = " & Val(Trim(TxtBuscar.Text))
     If OptB(1).Value = True Then Criterio = " WHERE Jurados.nombre LIKE  '" & TxtBuscar.Text & "%' "
     If OptB(2).Value = True Then Criterio = " WHERE Region.nombre LIKE  '" & TxtBuscar.Text & "%' "

     Call Actualizar(Criterio)
     
     FraBuscar.Visible = False: FraBotones.Visible = True
     Call BotonesMantenimiento(True)
     If Rs2.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias"
        PopupMenu Mensaje, , Me.Width, 0
        Call BotonesMantenimiento(False)
        CmdBusca.Enabled = True
     End If

     TxtBuscar.Text = ""
     If Err Then MnuMensaje.Caption = "Error al introducir datos": PopupMenu Mensaje:

    
  End If
End Sub

Private Sub TxtTelefono1_KeyPress(KeyAscii As Integer)
KeyAscii = FNum(KeyAscii)
End Sub

Private Sub TxtTelefono2_KeyPress(KeyAscii As Integer)
KeyAscii = FNum(KeyAscii)
End Sub
