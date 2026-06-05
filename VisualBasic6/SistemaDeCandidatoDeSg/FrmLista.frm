VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmLista 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Lista de Candidatos"
   ClientHeight    =   8085
   ClientLeft      =   90
   ClientTop       =   330
   ClientWidth     =   9975
   Icon            =   "FrmLista.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8085
   ScaleWidth      =   9975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdLista 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   60
      MaskColor       =   &H00000000&
      Picture         =   "FrmLista.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   1200
      Width           =   50
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5400
      MaskColor       =   &H00000000&
      Picture         =   "FrmLista.frx":0E14
      Style           =   1  'Graphical
      TabIndex        =   12
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   1950
      Width           =   50
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2325
      MaskColor       =   &H00000000&
      Picture         =   "FrmLista.frx":0F5E
      Style           =   1  'Graphical
      TabIndex        =   10
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   1950
      Width           =   50
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   75
      MaskColor       =   &H00000000&
      Picture         =   "FrmLista.frx":10A8
      Style           =   1  'Graphical
      TabIndex        =   8
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   1950
      Width           =   50
   End
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   75
      TabIndex        =   40
      Top             =   7125
      Width           =   9780
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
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
         Left            =   9060
         Picture         =   "FrmLista.frx":11F2
         Style           =   1  'Graphical
         TabIndex        =   58
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdEditar 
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
         Left            =   720
         Picture         =   "FrmLista.frx":1EBC
         Style           =   1  'Graphical
         TabIndex        =   57
         ToolTipText     =   "Editar"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdBuscar 
         Appearance      =   0  'Flat
         Caption         =   "&Busc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   2775
         Picture         =   "FrmLista.frx":2B86
         Style           =   1  'Graphical
         TabIndex        =   16
         Tag             =   "Dato"
         ToolTipText     =   "Buscar"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdOrdenar 
         Appearance      =   0  'Flat
         Caption         =   "&Orde"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   2100
         Picture         =   "FrmLista.frx":3850
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Ordenar"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdGrabar 
         Appearance      =   0  'Flat
         Caption         =   "&Graba"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   70
         Picture         =   "FrmLista.frx":4AB2
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Grabar"
         Top             =   70
         Width           =   600
      End
      Begin VB.CommandButton CmdRevertir 
         Appearance      =   0  'Flat
         Caption         =   "&Canc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   1425
         Picture         =   "FrmLista.frx":5D14
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   600
      End
      Begin VB.CommandButton CmdEliminar 
         Appearance      =   0  'Flat
         Caption         =   "D&elet"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   3450
         Picture         =   "FrmLista.frx":6F76
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         ToolTipText     =   "Eliminar"
         Top             =   75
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
         Left            =   7200
         Picture         =   "FrmLista.frx":81D8
         Style           =   1  'Graphical
         TabIndex        =   44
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
         Left            =   6675
         Picture         =   "FrmLista.frx":8922
         Style           =   1  'Graphical
         TabIndex        =   43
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
         Left            =   6150
         Picture         =   "FrmLista.frx":9092
         Style           =   1  'Graphical
         TabIndex        =   42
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
         Left            =   5625
         Picture         =   "FrmLista.frx":980A
         Style           =   1  'Graphical
         TabIndex        =   41
         TabStop         =   0   'False
         ToolTipText     =   "Primer Registros"
         Top             =   225
         Width           =   450
      End
      Begin VB.CommandButton CmdCandidato 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "Candi"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   4125
         Picture         =   "FrmLista.frx":9F5B
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Candidatos"
         Top             =   75
         Width           =   600
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6300
      TabIndex        =   37
      Top             =   960
      Width           =   1845
      Begin VB.OptionButton OptInscripcion 
         BackColor       =   &H00000000&
         Caption         =   "DEFINITIVA"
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
         Index           =   0
         Left            =   75
         TabIndex        =   39
         Tag             =   "Dato"
         Top             =   75
         Value           =   -1  'True
         Width           =   1620
      End
      Begin VB.OptionButton OptInscripcion 
         BackColor       =   &H00000000&
         Caption         =   "PROVISIONAL"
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
         Left            =   60
         TabIndex        =   38
         Tag             =   "Dato"
         Top             =   300
         Width           =   1665
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   8190
      TabIndex        =   34
      Top             =   975
      Width           =   1665
      Begin VB.OptionButton OptEstado 
         BackColor       =   &H00000000&
         Caption         =   "&SIN TACHA"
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
         Height          =   270
         Index           =   0
         Left            =   75
         TabIndex        =   35
         Tag             =   "Dato"
         Top             =   75
         Value           =   -1  'True
         Width           =   1530
      End
      Begin VB.OptionButton OptEstado 
         BackColor       =   &H00000000&
         Caption         =   "&TACHADO"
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
         Left            =   75
         TabIndex        =   36
         Tag             =   "Dato"
         Top             =   300
         Width           =   1500
      End
   End
   Begin VB.CommandButton CmdOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   5.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   180
      Picture         =   "FrmLista.frx":AC25
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   375
      Width           =   50
   End
   Begin VB.Frame FraBuscar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   75
      TabIndex        =   25
      Top             =   8250
      Visible         =   0   'False
      Width           =   9810
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Tipo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   4
         Left            =   1440
         TabIndex        =   56
         Top             =   360
         Width           =   2000
      End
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
         Left            =   9150
         Picture         =   "FrmLista.frx":AD6F
         Style           =   1  'Graphical
         TabIndex        =   45
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   600
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Distrito"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   3
         Left            =   1440
         TabIndex        =   32
         Top             =   150
         Width           =   2000
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Region"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   1
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   2000
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00000040&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   3600
         TabIndex        =   28
         Top             =   450
         Width           =   5415
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Codigo"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   120
         TabIndex        =   27
         Top             =   120
         Value           =   -1  'True
         Width           =   2000
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H00000000&
         Caption         =   "&Provincia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   600
         Width           =   2000
      End
   End
   Begin VB.Frame FraOrdenar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   0
      TabIndex        =   22
      Top             =   9300
      Visible         =   0   'False
      Width           =   10185
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Distrito"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   2
         Left            =   75
         TabIndex        =   30
         Top             =   525
         Width           =   2000
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Provincia"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   1
         Left            =   75
         TabIndex        =   24
         Top             =   300
         Width           =   2000
      End
      Begin VB.OptionButton OptO 
         BackColor       =   &H00000000&
         Caption         =   "&Region"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Index           =   0
         Left            =   75
         TabIndex        =   23
         Top             =   75
         Width           =   2000
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmLista.frx":BFD1
      Height          =   4635
      Left            =   75
      TabIndex        =   21
      Top             =   2400
      Width           =   9870
      _ExtentX        =   17410
      _ExtentY        =   8176
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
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
         Name            =   "Tahoma"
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
         MarqueeStyle    =   4
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   8820
      TabIndex        =   19
      Tag             =   "Dato"
      Top             =   1620
      Width           =   870
   End
   Begin VB.TextBox TxtNumero 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1725
      MaxLength       =   5
      TabIndex        =   5
      Tag             =   "Dato"
      Text            =   "9999"
      Top             =   1200
      Width           =   930
   End
   Begin MSComCtl2.DTPicker TxtFecha 
      Height          =   360
      Left            =   2640
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   1200
      Width           =   810
      _ExtentX        =   1429
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   16777215
      CalendarForeColor=   0
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "yyyy"
      Format          =   23855107
      UpDown          =   -1  'True
      CurrentDate     =   37180
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&TIPO LISTA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   990
   End
   Begin VB.Label LblIdLista 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDRegion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   780
      TabIndex        =   55
      Top             =   900
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label LblLista 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      TabIndex        =   54
      Top             =   1200
      Width           =   1545
   End
   Begin VB.Label LblTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "TIPO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6900
      TabIndex        =   53
      Top             =   75
      Visible         =   0   'False
      Width           =   420
   End
   Begin VB.Label LblIDTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDTIPO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7980
      TabIndex        =   52
      Top             =   60
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5325
      TabIndex        =   11
      Tag             =   "No"
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2325
      TabIndex        =   9
      Tag             =   "No"
      Top             =   1650
      Width           =   960
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5400
      TabIndex        =   51
      Top             =   1950
      Width           =   4500
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   2325
      TabIndex        =   50
      Top             =   1950
      Width           =   2955
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      TabIndex        =   49
      Top             =   1950
      Width           =   2205
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDDistrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7125
      TabIndex        =   48
      Top             =   1650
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
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3750
      TabIndex        =   47
      Top             =   1650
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
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   900
      TabIndex        =   46
      Top             =   1650
      Visible         =   0   'False
      Width           =   765
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&REGION"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   7
      Top             =   1650
      Width           =   660
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "ORGANIZACION POLITICA"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   150
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   2205
   End
   Begin VB.Label LblOrganizacion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   225
      TabIndex        =   33
      ToolTipText     =   "Hacer un Click para Borrar la Organizacion Politica"
      Top             =   375
      Width           =   9555
   End
   Begin VB.Label LblMensaje 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   270
      Left            =   2340
      TabIndex        =   31
      Top             =   120
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label Label7 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "RESOLUCION"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1725
      TabIndex        =   4
      Top             =   900
      Width           =   2325
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDOrganizacion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4800
      TabIndex        =   20
      Top             =   75
      Visible         =   0   'False
      Width           =   1290
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000080&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      FillColor       =   &H00FF00FF&
      Height          =   765
      Left            =   75
      Top             =   75
      Width           =   9840
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
   Begin VB.Menu MnuOperacion 
      Caption         =   "Operacion"
      Visible         =   0   'False
      Begin VB.Menu MnuOrganizacion 
         Caption         =   "Editar Organizacion Politica"
      End
   End
End
Attribute VB_Name = "FrmLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private CODIGO As Integer, FECHA As String * 4, NUMERO As Double, IDORGANIZACION As Double
Private TIPO As Integer, INSCRIPCION As Byte, Estado As Byte, UBIGEO As String * 6
Private CRITERIOBUSCAR As String

Private Sub PUbi()
  If Trim(LblIDTipo.Caption) = "1" Then
     LblIDRegion.Caption = ""
     LblIDProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblRegion.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
    ElseIf Trim(LblIDTipo.Caption) = "2" Then
     LblIDProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
    ElseIf Trim(LblIDTipo.Caption) = "3" Then
     LblIDDistrito.Caption = ""
     LblDistrito.Caption = ""
  End If
End Sub

Private Sub CmdBuscar_Click()
  FraBuscar.Visible = True
  FraBotones.Visible = False
  FraOrdenar.Visible = False
  TxtBuscar.SetFocus
End Sub

Private Sub CmdCancelar_Click()
  FraBuscar.Visible = False
  FraBotones.Visible = True
End Sub

Private Sub CmdCandidato_Click()
  If Grabar = 2 Then Exit Sub
  
  If Rs1.State = adStateClosed Then Exit Sub
  If Rs1.RecordCount = 0 Then Exit Sub
  TLista.IDORGANIZACION = Val(Trim(LblIDOrganizacion.Caption)) 'idorganizacion
  TLista.IDLISTA = 0 & Rs1!CODIGO 'idlista
  TLista.TIPO = "" & Rs1!TIPO
  TLista.IDTIPO = 0 & Rs1!IDTIPO
  TLista.ORGANIZACION = "" & LblOrganizacion.Caption
   
  TLista.IDREGION = "" & Rs1!IDREGION
  TLista.REGION = "" & Rs1!REGION
  
  
  Glo.CONSULTA = "Candidato"
  FrmCandidato.Show vbModal
  
  LblMensaje.Caption = "¿Es La misma Organizacion Politica?"
  LblMensaje.Visible = True
  Call Espera(5)
  
  LblMensaje.Visible = False
  
  If TxtFecha.Visible = True Then TxtFecha.SetFocus
  
End Sub

Private Sub CmdDistrito_Click()
 If Val(Trim(LblIDProvincia.Caption)) = 0 Then
     Exit Sub
 End If
 
 If Val(Trim(LblIdLista.Caption)) = 1 Or Val(Trim(LblIdLista.Caption)) = 2 Then
    MsgBox ("Por favor cambie el tipo de lista a DISTRITAL")
    Exit Sub
 End If

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Distrito"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  TConsulta.IDD = Val(Trim(LblIDProvincia.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDDistrito.Caption = TConsulta.ID
     LblDistrito.Caption = TConsulta.NOMBRE
  End If

End Sub

Private Sub CmdLista_Click()


  TConsulta.Pin = False
  TConsulta.ID = Val(Trim(LblIDTipo.Caption))
  TConsulta.NOMBRE = "TipoLista"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIdLista.Caption = TConsulta.ID
     LblLista.Caption = TConsulta.NOMBRE
     Call PUbi
  End If
  TxtNumero.SetFocus
End Sub

Private Sub CmdOrganizacion_Click()

  If Grabar = 2 Then Exit Sub
  
  Glo.CONSULTA = "Organizacion"
  
  TOrganizacion.Pin = False
  FrmBuscaOrganizacion.Show vbModal
  
  If TOrganizacion.Pin = True Then

     LblIDRegion.Caption = ""
     LblRegion.Caption = ""
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblDistrito.Caption = ""
     CmdRegion.Enabled = True
     CmdProvincia.Enabled = True
     CmdDistrito.Enabled = True
     Call PObj(Me, True, True)
  
     LblIDOrganizacion.Caption = TOrganizacion.CODIGO
     LblOrganizacion.Caption = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
     LblOrganizacion.ToolTipText = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
     LblIDTipo.Caption = "" & TOrganizacion.IDTIPO
     LblTipo.Caption = "" & TOrganizacion.TIPO
    
     LblIDRegion.Caption = "" & TOrganizacion.IDREGION
     LblRegion.Caption = "" & TOrganizacion.REGION

     LblIDProvincia.Caption = "" & TOrganizacion.IDPROVINCIA
     LblProvincia.Caption = "" & TOrganizacion.PROVINCIA

     LblIDDistrito.Caption = "" & TOrganizacion.IDDISTRITO
     LblDistrito.Caption = "" & TOrganizacion.DISTRITO
     
     OptEstado(0).Value = True
     OptInscripcion(0).Value = True
     TxtFecha.Value = "01/04/03"
  
     LblRegion.Enabled = True: CmdRegion.Enabled = True
     LblProvincia.Enabled = True: CmdProvincia.Enabled = True
     LblDistrito.Enabled = True: CmdDistrito.Enabled = True
     LblLista.Enabled = True
     If TOrganizacion.IDTIPO = 1 Then
        LblIdLista.Caption = 1
        LblLista.Caption = "REGIONAL"
       ElseIf TOrganizacion.IDTIPO = 2 Then
        LblRegion.Enabled = False
        CmdRegion.Enabled = False
        LblIdLista.Caption = 1
        LblLista.Caption = "REGIONAL"
       ElseIf TOrganizacion.IDTIPO = 3 Then
        LblRegion.Enabled = False
        CmdRegion.Enabled = False
        LblProvincia.Enabled = False
        CmdProvincia.Enabled = False
        LblIdLista.Caption = 2
        LblLista.Caption = "PROVINCIAL"
       ElseIf TOrganizacion.IDTIPO = 4 Then
        LblRegion.Enabled = False
        CmdRegion.Enabled = False
        LblProvincia.Enabled = False
        CmdProvincia.Enabled = False
        LblDistrito.Enabled = False
        CmdDistrito.Enabled = False
        LblLista.Enabled = False
        LblIdLista.Caption = 3
        LblLista.Caption = "DISTRITAL"
     End If
                
     Call PCuanto
      
     Call Actualizar(" AND Lista.idorganizacion = '" & TOrganizacion.CODIGO & "'")
     CRITERIOBUSCAR = " AND Lista.idorganizacion = '" & TOrganizacion.CODIGO & "'"

     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)

     TxtFecha.SetFocus
  End If
End Sub

Private Sub Actualizar(Optional sCriterio As String = "")
  
  If Rs1.State = adStateOpen Then Rs1.Close
  sSql = "SELECT TOP 80 Lista.codigo AS codigo, Lista.fecha AS fecha, Lista.numero AS numero, " & _
  "Lista.idorganizacion AS idorganizacion, " & _
  "CASE WHEN Lista.idtipo = '1' THEN 'REGIONAL' WHEN Lista.idtipo = '2' THEN 'PROVINCIAL'" & _
  "WHEN Lista.idtipo = '3'THEN 'DISTRITAL' END AS Tipo, " & _
  "Ubigeo.region as Region, Ubigeo.provincia as Provincia, Ubigeo.distrito AS Distrito, " & _
  "Ubigeo.ubiregion AS idregion, Ubigeo.ubiprovincia AS idprovincia, Ubigeo.ubidistrito AS iddistrito, Ubigeo.ubigeo AS ubigeo, " & _
  "Lista.idtipo AS idtipo, Lista.inscripcion AS inscripcion, Lista.estado AS estado " & _
  "FROM Lista LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
  "WHERE Lista.idproceso = '?' ? " & _
  "ORDER BY Lista.tipo, Ubigeo.region, Ubigeo.provincia, Ubigeo.distrito "
 
  Rs1.Source = SQLParams(sSql, Glo.idproceso, sCriterio)
  Rs1.Open
  Set DataGrid1.DataSource = Rs1
  Call sGrid
  
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)

  CmdEditar.Enabled = Estado: CmdEliminar.Enabled = Estado
  CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado

  CmdNavegar(0).Enabled = Estado: CmdNavegar(1).Enabled = Estado
  CmdNavegar(2).Enabled = Estado: CmdNavegar(3).Enabled = Estado
  
  If Grabar = 2 Then
     CmdBuscar.Enabled = False
   Else
     CmdBuscar.Enabled = True
  End If
  
End Sub

Private Sub CmdNavegar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
  On Error Resume Next
     Select Case Index
            Case 0: If Rs1.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveFirst
            Case 1: Rs1.Move -1
                    If Rs1.BOF = True Then Rs1.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 2: Rs1.Move 1
                    If Rs1.EOF = True Then Rs1.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje, , Me.Width, 0
            Case 3: If Rs1.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje, , Me.Width, 0 Else Rs1.MoveLast
     End Select
  On Error GoTo 0
End Sub

Private Sub CmdOrdenar_Click()
  FraBotones.Visible = False
  FraOrdenar.Visible = True
End Sub

Private Sub CmdEditar_Click()

  Grabar = 2

  DataGrid1.Enabled = False
  TxtCodigo.Locked = True
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  CmdEditar.Enabled = False
  
  Call MoverCursor
  
End Sub

Private Sub CmdEliminar_Click()

 If Rs1.State = adStateClosed Then Exit Sub
 If Rs1.RecordCount = 0 Then Exit Sub
  If MsgBox("Seguro que desea eliminar la Lista y sus Candidatos", vbQuestion + 4) = 6 Then
  
     CODIGO = 0 & Rs1!CODIGO
  
     sSql = "DELETE FROM Lista WHERE CODIGO = ?"
     Cmd.CommandText = SQLParams(sSql, CODIGO)
     Cmd.Execute
     
     Call Actualizar(" AND Lista.idorganizacion = '" & Val(Trim(LblIDOrganizacion.Caption)) & "'")
     Call BotonesMantenimiento(True)
     Call BotonesGrabar(False)
     Call PObj(Me, True, True)
     TxtCodigo.Locked = True
     TxtFecha.Value = "20/08/02"
     OptInscripcion(0).Value = True
     OptEstado(0).Value = True
     TxtFecha.SetFocus
     Call PCuanto

     If Rs1.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
End Sub

Private Sub CmdGrabar_Click()
  If Val(Trim(LblIDOrganizacion.Caption)) = 0 Then
     MsgBox ("Por favor Ingrese Organizacion Politica")
     Exit Sub
  End If
  
  Call Variables
     
  If Val(Trim(LblIdLista.Caption)) = 0 Then
     MsgBox ("Por favor ingrese tipo de lista")
     Exit Sub
  End If
     
  If Val(Trim(LblIdLista.Caption)) = 1 And Val(Trim(LblIDRegion.Caption)) = 0 Then
     MsgBox ("Por favor ingrese la Region")
     Exit Sub
    ElseIf Val(Trim(LblIdLista.Caption)) = 2 And Val(Trim(LblIDProvincia.Caption)) = 0 Then
     MsgBox ("Por favor ingrese la Provincia")
     Exit Sub
    ElseIf Val(Trim(LblIdLista.Caption)) = 3 And Val(Trim(LblIDDistrito.Caption)) = 0 Then
      MsgBox ("Por favor ingrese la Distrito")
      Exit Sub
  End If
  
  If PRepetido = True Then GoTo 10
  
  If Grabar = 1 Then
     sSql = "INSERT INTO Lista (fecha, numero, idorganizacion, idtipo, ubigeo, " & _
     "inscripcion, estado, ingreso, fechaingreso, idproceso) VALUES " & _
     "('?','?','?','?','?','?','?','?',GETDATE(),'?')"
     Cmd.CommandText = SQLParams(sSql, FECHA, NUMERO, IDORGANIZACION, TIPO, UBIGEO, _
                       INSCRIPCION, Estado, Glo.IDUSUARIO, Glo.idproceso)
     Cmd.Execute
     
     If RsC.State = adStateOpen Then RsC.Close
     sSql = "SELECT SCOPE_IDENTITY() AS [SCOPE_IDENTITY]"
     RsC.Source = sSql
     RsC.Open
     If RsC.RecordCount <> 0 Then
        CODIGO = 0 & RsC(0)
     End If
     RsC.Close
     
    ElseIf Grabar = 2 Then
     sSql = "UPDATE Lista SET fecha = '?', numero ='?', idorganizacion = '?', " & _
     "idtipo = '?', ubigeo = '?', inscripcion = '?', estado = '?', edicion = '?', " & _
     "fechaedicion = GETDATE(), idproceso = '?' WHERE codigo = ?"
     Cmd.CommandText = SQLParams(sSql, FECHA, NUMERO, IDORGANIZACION, TIPO, UBIGEO, _
                       INSCRIPCION, Estado, Glo.IDUSUARIO, Glo.idproceso, CODIGO)
     Cmd.Execute
     
     CODIGO = Val(Trim(TxtCodigo.Text))
     
  End If
 
  If Grabar = 1 Then
     Call Actualizar(" AND Lista.idorganizacion = '" & Val(Trim(LblIDOrganizacion.Caption)) & "'")
 
    ElseIf Grabar = 2 Then
     Call Actualizar(CRITERIOBUSCAR)
     Rs1.Find " codigo = '" & Val(Trim(CODIGO)) & "'"
  End If

  
10:



 Call PCuanto
 DataGrid1.Enabled = True
 
 Call PObj(Me, True, True)
 Call PUbi
 
 TxtCodigo.Locked = True
 TxtFecha.Value = "01/04/03"
 OptInscripcion(0).Value = True
 OptEstado(0).Value = True
 TxtFecha.SetFocus
 Grabar = 1
 
 Call BotonesGrabar(False)
 Call BotonesMantenimiento(True)
 

 
End Sub

Private Sub CmdProvincia_Click()
  If Val(Trim(LblIDRegion.Caption)) = 0 Then
     Exit Sub
  End If
  
  If Val(Trim(LblIdLista.Caption)) = 1 Then
    MsgBox ("Por favor cambie el tipo de lista a PROVINCIAL")
    Exit Sub
  End If
  
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.NOMBRE
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
     CmdDistrito.SetFocus
  End If
  
End Sub

Private Sub CmdRegion_Click()
  If Val(Trim(LblIDOrganizacion.Caption)) <= 0 Then
     MsgBox ("Ingrese Organizacion Politica")
     Exit Sub
  End If
  
  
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
    Call MoverCursor
    Call PObj(Me, True, True)
    TxtCodigo.Locked = True
    TxtFecha.Value = "01/04/03"
    OptInscripcion(0).Value = True
    OptEstado(0).Value = True
    TxtFecha.SetFocus
    Call PUbi
    DataGrid1.Enabled = True
    If Rs1.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If


End Sub
Private Sub CmdSalir_Click()
    Unload Me
End Sub
Private Sub PosicionarControles()
  DataGrid1.Height = Me.Height - 3900
  FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100, DataGrid1.Width
  FraOrdenar.Move FraBotones.Left, FraBotones.Top, FraBotones.Width
  FraBuscar.Move FraBotones.Left, FraBotones.Top, FraBotones.Width
  CmdSalir.Move FraBotones.Width - CmdSalir.Width - 50

      
End Sub
Private Sub sGrid()


 DataGrid1.Columns(0).Width = 0
 DataGrid1.Columns(1).Width = 0
 DataGrid1.Columns(2).Width = 0
DataGrid1.Columns(3).Width = 0

DataGrid1.Columns(4).Width = 2000
DataGrid1.Columns(5).Width = 1500
DataGrid1.Columns(6).Width = 2300
DataGrid1.Columns(7).Width = 3000

DataGrid1.Columns(8).Width = 0
DataGrid1.Columns(9).Width = 0
DataGrid1.Columns(10).Width = 0
DataGrid1.Columns(11).Width = 0
DataGrid1.Columns(12).Width = 0
DataGrid1.Columns(13).Width = 0
DataGrid1.Columns(14).Width = 0

End Sub

Private Sub DataGrid1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 Then
       If Rs1.State = adStateClosed Then Exit Sub
       If Rs1.RecordCount = 0 Then Exit Sub
       MnuOrganizacion.Caption = "Cambiar de Organizacion"
       PopupMenu MnuOperacion, , Me.Width, 0
    End If
End Sub

Private Sub Form_Initialize()

  DataGrid1.Splits(0).Size = 650
  DataGrid1.Splits(0).AllowSizing = False
  DataGrid1.Splits(0).SizeMode = dbgExact
  If TxtNumero.Visible = True Then TxtNumero.SetFocus
  
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
  Grabar = 1
  Call PObj(Me, True, True)
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(False)
  
  Me.Height = 8500
  Me.Width = 10065
  
  TxtCodigo.Locked = True
  TxtFecha.Value = "01/04/03"
  OptInscripcion(0).Value = True
  OptEstado(0).Value = True
  
End Sub


Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado
End Sub
Private Sub MoverCursor()

  If Rs1.State = adStateClosed Then Exit Sub
  If Rs1.EOF = True Or Rs1.BOF = True Then Exit Sub
  
  TxtCodigo.Text = "" & Rs1!CODIGO
  If Not IsNull(Rs1!FECHA) Then
     TxtFecha.Value = "01/01/" & Rs1!FECHA
  End If
  
  TxtNumero.Text = "" & Rs1!NUMERO
  
  If Not IsNull(Rs1!INSCRIPCION) Then
     If Val(Rs1!INSCRIPCION) = 1 Then OptInscripcion(0).Value = True
     If Val(Rs1!INSCRIPCION) = 0 Then OptInscripcion(1).Value = True
  End If
  
  LblIdLista.Caption = "" & Rs1!IDTIPO
  LblLista.Caption = "" & Rs1!TIPO
  
  LblIDRegion.Caption = "" & Rs1!IDREGION
  LblIDProvincia.Caption = "" & Rs1!IDPROVINCIA
  LblIDDistrito.Caption = "" & Rs1!IDDISTRITO
  
  LblRegion.Caption = "" & Rs1!REGION
  LblProvincia.Caption = "" & Rs1!PROVINCIA
  LblDistrito.Caption = "" & Rs1!DISTRITO

   If Not IsNull(Rs1!Estado) Then
     If Val(Rs1!Estado) = 1 Then OptEstado(0).Value = True
     If Val(Rs1!Estado) = 0 Then OptEstado(1).Value = True
  End If
End Sub

Private Sub Variables()


  
  CODIGO = Val(Trim(TxtCodigo.Text))
  FECHA = Format(TxtFecha.Value, "yyyy")
  NUMERO = Val(Trim(TxtNumero.Text))
  IDORGANIZACION = Val(Trim(LblIDOrganizacion.Caption))
  
  TIPO = Val(Trim(LblIdLista.Caption))
  
  UBIGEO = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
  String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
  String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
  

  If OptInscripcion(0).Value = True Then
     INSCRIPCION = "1"
    ElseIf OptInscripcion(1).Value = True Then
      INSCRIPCION = "0"
  End If
  
  If OptEstado(0).Value = True Then
     Estado = "1"
    ElseIf OptEstado(1).Value = True Then
     Estado = "0"
  End If
  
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
  Call PConectaPadron(False)
  Call Cerrar
  
End Sub

Private Sub Form_Resize()
  Call PosicionarControles
  If CmdOrganizacion.Visible = True Then CmdOrganizacion.SetFocus
End Sub

Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LblLista_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdLista_Click
     ElseIf Button = 2 Then
       LblIdLista.Caption = 0
       LblLista.Caption = ""
    End If
End Sub

Private Sub LblOrganizacion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdOrganizacion_Click
     ElseIf Button = 2 Then
       LblIDOrganizacion.Caption = 0
       LblOrganizacion.Caption = ""
       LblTipo.Caption = ""
    End If
End Sub

Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdProvincia_Click
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblIDDistrito.Caption = 0
       LblProvincia.Caption = ""
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdRegion_Click
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblIDProvincia.Caption = 0
       LblIDDistrito.Caption = 0
       LblRegion.Caption = ""
       LblProvincia.Caption = ""
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub MnuOrganizacion_Click()
   Glo.CONSULTA = "Organizacion"
        
   TOrganizacion.Pin = False
   FrmBuscaOrganizacion.Show vbModal
       
   If TOrganizacion.Pin = True Then
      sSql = "UPDATE Lista SET idorganizacion = '?' WHERE codigo = '?' "
      Cmd.CommandText = SQLParams(sSql, TOrganizacion.CODIGO, Rs1!CODIGO)
      Cmd.Execute
      Call Actualizar(" AND Lista.idorganizacion = '" & Val(Trim(LblIDOrganizacion.Caption)) & "'")
   End If
   
End Sub

Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub

Private Sub OptEstado_Click(Index As Integer)
  If CmdRegion.Visible = True And CmdRegion.Enabled = True Then CmdRegion.SetFocus
End Sub

Private Sub OptO_Click(Index As Integer)
  If OptO(0).Value = True Then Campo = "region"
  If OptO(1).Value = True Then Campo = "provincia"
  If OptO(2).Value = True Then Campo = "distrito"
  Rs1.Sort = Campo
  FraBotones.Visible = True
  FraOrdenar.Visible = False
  For i = 0 To OptO.Count - 1
      OptO(i).Value = False
  Next i
End Sub
Function PRepetido() As Boolean
    PRepetido = False
    If RsC.State = adStateOpen Then RsC.Close
    
    sSql = "SELECT Lista.codigo AS codigo, Lista.idtipo AS idtipo "
    
    If TIPO = 1 Then
       sSql = sSql & " FROM Lista WHERE Lista.idtipo = '1' AND " & _
       "Lista.idorganizacion = '?' AND Lista.ubigeo = '?' AND Lista.idproceso = '?' "
       RsC.Source = SQLParams(sSql, IDORGANIZACION, UBIGEO, Glo.idproceso)
      ElseIf TIPO = 2 Then
       sSql = sSql & " FROM Lista WHERE Lista.idtipo = '2' AND " & _
       "Lista.idorganizacion = '?' AND Lista.ubigeo = '?' AND Lista.idproceso = '?' "
       RsC.Source = SQLParams(sSql, IDORGANIZACION, UBIGEO, Glo.idproceso)
      ElseIf TIPO = 3 Then
       sSql = sSql & " FROM Lista WHERE Lista.idtipo = '3' AND " & _
       "Lista.idorganizacion = '?' AND Lista.ubigeo = '?' AND Lista.idproceso = '?' "
       RsC.Source = SQLParams(sSql, IDORGANIZACION, UBIGEO, Glo.idproceso)
    End If
    RsC.Open
    If RsC.RecordCount <> 0 Then
       If Grabar = 1 Then
          Criterio = " AND Lista.codigo = '" & RsC!CODIGO & "' "
          Call Actualizar(Criterio)
       
          PRepetido = True
          MsgBox ("Existe La Lista")
       End If
    End If
    RsC.Close
     
     
     
End Function


Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)

  If KeyCode = 13 Then
     'Rs1.Filter = adFilterNone
     If Trim(TxtBuscar.Text) = "" Then Exit Sub
         
     Dim sLugar As String
     If OptB(0).Value = True Then sLugar = "Lista.codigo = " & Val(Trim(TxtBuscar.Text))
     If OptB(1).Value = True Then sLugar = "Ubigeo.region LIKE '%" & Trim(TxtBuscar.Text) & "%' "
     If OptB(2).Value = True Then sLugar = "Ubigeo.provincia LIKE '%" & Trim(TxtBuscar.Text) & "%' "
     If OptB(3).Value = True Then sLugar = "Ubigeo.distrito LIKE '%" & Trim(TxtBuscar.Text) & "%' "
     If OptB(4).Value = True Then sLugar = "Lista.idtipo = " & Val(Trim(TxtBuscar.Text))


     Criterio = " AND Lista.idorganizacion = '?' AND ? "
     Criterio = SQLParams(Criterio, Val(Trim(LblIDOrganizacion.Caption)), sLugar)
          
     CRITERIOBUSCAR = Criterio
          
     Call Actualizar(Criterio)
                      
     FraBuscar.Visible = False
     FraBotones.Visible = True

     Call BotonesMantenimiento(True)
              
     If Rs1.RecordCount = 0 Then
        MnuMensaje.Caption = "No se encontraron coincidencias"
        PopupMenu Mensaje, , Me.Width, 0
        Call BotonesMantenimiento(False)
     End If
     TxtBuscar.Text = ""
     
  End If
  
End Sub


Private Sub PCuanto()

  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT COUNT(codigo) FROM Lista Where idorganizacion = '?' AND Lista.idproceso = '?'"
  RsC.Source = SQLParams(sSql, Val(Trim(LblIDOrganizacion.Caption)), Glo.idproceso)
  RsC.Open
  
  If RsC.RecordCount <> 0 Then
    DataGrid1.Caption = "" & RsC(0) & " Listas"
  End If
  RsC.Close
  
End Sub

Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
KeyAscii = FNum(KeyAscii)
End Sub
