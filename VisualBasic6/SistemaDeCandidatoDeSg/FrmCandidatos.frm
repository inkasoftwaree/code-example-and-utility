VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDatGrd.ocx"
Begin VB.Form FrmCandidato 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   9045
   ClientLeft      =   3540
   ClientTop       =   3930
   ClientWidth     =   11745
   ControlBox      =   0   'False
   FillColor       =   &H0080FF80&
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmCandidatos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9045
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdEditaLista 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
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
      Left            =   3780
      Picture         =   "FrmCandidatos.frx":1AE2
      Style           =   1  'Graphical
      TabIndex        =   44
      ToolTipText     =   "Editar Lista de la Misma Org. Politica"
      Top             =   8205
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.CommandButton CmdEditaOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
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
      Left            =   3150
      Picture         =   "FrmCandidatos.frx":27AC
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Editar Organizacion Politica"
      Top             =   8205
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.CommandButton CmdActualizar 
      Appearance      =   0  'Flat
      Caption         =   "&Actu"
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
      Left            =   4410
      Picture         =   "FrmCandidatos.frx":2F16
      Style           =   1  'Graphical
      TabIndex        =   42
      ToolTipText     =   "Actualizar Candidato"
      Top             =   8205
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
      Left            =   600
      Picture         =   "FrmCandidatos.frx":3BE0
      Style           =   1  'Graphical
      TabIndex        =   41
      ToolTipText     =   "Grabar registro"
      Top             =   8205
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
      Left            =   1890
      Picture         =   "FrmCandidatos.frx":4E42
      Style           =   1  'Graphical
      TabIndex        =   40
      ToolTipText     =   "Cancelar operacion"
      Top             =   8205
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
      Left            =   2520
      Picture         =   "FrmCandidatos.frx":60A4
      Style           =   1  'Graphical
      TabIndex        =   39
      TabStop         =   0   'False
      ToolTipText     =   "Eliminar registro"
      Top             =   8205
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
      Left            =   1260
      Picture         =   "FrmCandidatos.frx":7306
      Style           =   1  'Graphical
      TabIndex        =   38
      ToolTipText     =   "Editar Cabecera del Expediente"
      Top             =   8205
      Width           =   600
   End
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
      Left            =   11070
      Picture         =   "FrmCandidatos.frx":7FD0
      Style           =   1  'Graphical
      TabIndex        =   37
      ToolTipText     =   "Salir del Formulario"
      Top             =   8205
      Width           =   600
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   8160
      MaskColor       =   &H00000000&
      Picture         =   "FrmCandidatos.frx":8C9A
      Style           =   1  'Graphical
      TabIndex        =   29
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   960
      Visible         =   0   'False
      Width           =   50
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmCandidatos.frx":8DE4
      Height          =   6735
      Left            =   600
      TabIndex        =   16
      Top             =   1350
      Width           =   11085
      _ExtentX        =   19553
      _ExtentY        =   11880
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
         MarqueeStyle    =   1
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TxtObservacion 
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
      Left            =   3510
      MaxLength       =   300
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   27
      Tag             =   "Dato"
      Top             =   960
      Width           =   4560
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "&Rapido"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   11700
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Actualizar Candidato"
      Top             =   8190
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   750
      Left            =   5130
      MaxLength       =   300
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   8205
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.ComboBox CboEstado 
      Appearance      =   0  'Flat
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
      Height          =   360
      ItemData        =   "FrmCandidatos.frx":8DF9
      Left            =   600
      List            =   "FrmCandidatos.frx":8DFB
      TabIndex        =   22
      Text            =   "CboEstado"
      Top             =   960
      Width           =   2805
   End
   Begin VB.CommandButton CmdPadron 
      Appearance      =   0  'Flat
      Caption         =   "&Padron"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   6570
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Actualizar Candidato"
      Top             =   8565
      Width           =   780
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
      Left            =   600
      MaxLength       =   2
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   300
      Width           =   525
   End
   Begin VB.TextBox TxtLE 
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
      Left            =   9990
      MaxLength       =   8
      TabIndex        =   11
      Tag             =   "Dato"
      Top             =   300
      Width           =   1095
   End
   Begin VB.TextBox TxtApellidoM 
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
      Left            =   5490
      MaxLength       =   100
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   300
      Width           =   2000
   End
   Begin VB.TextBox TxtApellidoP 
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
      Left            =   3465
      MaxLength       =   100
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   300
      Width           =   2000
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   11970
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   7830
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.TextBox TxtNombre 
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
      Left            =   7515
      MaxLength       =   150
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   300
      Width           =   2445
   End
   Begin VB.ComboBox CboTipo 
      Appearance      =   0  'Flat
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
      Height          =   360
      ItemData        =   "FrmCandidatos.frx":8DFD
      Left            =   1215
      List            =   "FrmCandidatos.frx":8DFF
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   300
      Width           =   2205
   End
   Begin VB.OptionButton OptSexo 
      BackColor       =   &H00000000&
      Caption         =   "&F"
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
      Height          =   215
      Index           =   1
      Left            =   11160
      TabIndex        =   15
      Tag             =   "Dato"
      ToolTipText     =   "Femenino"
      Top             =   450
      Width           =   465
   End
   Begin VB.OptionButton OptSexo 
      BackColor       =   &H00000000&
      Caption         =   "&M"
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
      Height          =   215
      Index           =   0
      Left            =   11160
      TabIndex        =   14
      Tag             =   "Dato"
      ToolTipText     =   "Masculino"
      Top             =   180
      Value           =   -1  'True
      Width           =   555
   End
   Begin VB.CheckBox ChkVerifica 
      BackColor       =   &H00000000&
      Caption         =   "Enter"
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
      Left            =   9480
      TabIndex        =   13
      Top             =   675
      Value           =   2  'Grayed
      Width           =   1290
   End
   Begin VB.Image Image1 
      Height          =   9195
      Left            =   -45
      Picture         =   "FrmCandidatos.frx":8E01
      Top             =   -90
      Width           =   570
   End
   Begin VB.Label LblIDTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDTipo"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   11430
      TabIndex        =   36
      Top             =   7290
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.Label LblProvinciaE 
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
      Left            =   8160
      TabIndex        =   35
      Tag             =   "No"
      Top             =   720
      Visible         =   0   'False
      Width           =   960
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
      Left            =   8175
      TabIndex        =   34
      Tag             =   "Dato"
      Top             =   960
      Visible         =   0   'False
      Width           =   3510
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
      Left            =   7560
      TabIndex        =   33
      Top             =   8565
      Visible         =   0   'False
      Width           =   2835
   End
   Begin VB.Label LblIDProvincia 
      BackColor       =   &H00FFC0FF&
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
      Left            =   10320
      TabIndex        =   32
      Tag             =   "Dato"
      Top             =   780
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Label LblIDRegion 
      BackColor       =   &H00FFC0FF&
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
      Left            =   9030
      TabIndex        =   31
      Top             =   8235
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label LblRegionE 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "REGION"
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
      Left            =   7560
      TabIndex        =   30
      Top             =   8295
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "OBSERVACION"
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
      Left            =   3480
      TabIndex        =   28
      Tag             =   "No"
      Top             =   705
      Width           =   1260
   End
   Begin VB.Label LblIDEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDEstado"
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
      Left            =   1515
      TabIndex        =   24
      Top             =   705
      Width           =   750
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "ESTADO"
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
      Left            =   600
      TabIndex        =   23
      Tag             =   "No"
      Top             =   705
      Width           =   720
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "N°"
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
      Left            =   600
      TabIndex        =   0
      Top             =   60
      Width           =   210
   End
   Begin VB.Label LblTipo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "TIPO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   12600
      TabIndex        =   20
      Top             =   7290
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDORGANIZACION"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   11370
      TabIndex        =   19
      Top             =   7020
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.Label LblIDLista 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "IDLISTA"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   11520
      TabIndex        =   18
      Top             =   7650
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label11 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "LE/DNI"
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
      Left            =   9990
      TabIndex        =   10
      Tag             =   "No"
      Top             =   60
      Width           =   570
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "APELLIDO MATERNO"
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
      Left            =   5490
      TabIndex        =   6
      Tag             =   "No"
      Top             =   60
      Width           =   1755
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "APELLIDO PATERNO"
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
      Left            =   3465
      TabIndex        =   4
      Tag             =   "No"
      Top             =   60
      Width           =   1710
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "NOMBRE"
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
      Left            =   7515
      TabIndex        =   8
      Tag             =   "No"
      Top             =   60
      Width           =   735
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "ID"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   6720
      TabIndex        =   17
      Top             =   8595
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "CARGO"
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
      Left            =   1215
      TabIndex        =   2
      Tag             =   "No"
      Top             =   60
      Width           =   615
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmCandidato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Codigo As Double, IDLISTA As Double, IDORGANIZACION As Double
Private FECHA As String, IDTIPO As String, Nombre As String
Private APELLIDOP As String, APELLIDOM As String, NUMERO As Integer
Private LE As String, Sexo As Byte
Private VERIFICA As Byte, Estado As Byte, OBSERVACION As String
Private Ubigeo As String * 6
Private Sub CboEstado_Change()
  If CboEstado.ListIndex = -1 Then Exit Sub
  LblIDEstado.Caption = CboEstado.ItemData(CboEstado.ListIndex)
End Sub

Private Sub CboEstado_Click()
  If CboEstado.ListIndex = -1 Then Exit Sub
  LblIDEstado.Caption = CboEstado.ItemData(CboEstado.ListIndex)
End Sub

Private Sub CboEstado_GotFocus()
 Resp = SendMessageLong(CboEstado.hwnd, &H14F, True, 0)
End Sub

Private Sub CboTipo_Click()
  If CboTipo.Visible = True Then TxtLE.SetFocus
End Sub

Private Sub CboTipo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then TxtLE.SetFocus
End Sub

Private Sub ChkVerifica_Click()
  If ChkVerifica.Value = 0 Then
     ChkVerifica.Caption = "Error"
    ElseIf ChkVerifica.Value = 1 Then
     ChkVerifica.Caption = "OK"
    ElseIf ChkVerifica.Value = 2 Then
     ChkVerifica.Caption = "Enter"
  End If
End Sub

Private Sub CmdActualizar_Click()
  Call Actualizar(" WHERE Candidato.idlista = " & Val(Trim(LblIDLista.Caption)))
End Sub

Private Sub CmdEditaLista_Click()

  TLista.Pin = False
  TLista.IDORGANIZACION = Val(Trim(LblIDOrganizacion.Caption))
  FrmListadoLista.Show vbModal
  If TLista.Pin = True Then
     sSql = "UPDATE Candidato SET idlista = '?' WHERE idlista = ?"
     cmd.CommandText = SQLParams(sSql, Trim(TLista.IDLISTA), Trim(LblIDLista.Caption))
     cmd.Execute
  End If
  
End Sub

Private Sub CmdEditaOrganizacion_Click()

  TOrganizacion.Pin = False
  Glo.Consulta = "Organizacion"
  FrmBuscaOrganizacion.Show vbModal
  
  If TOrganizacion.Pin = True Then
     TLista.Pin = False
     TLista.IDORGANIZACION = TOrganizacion.Codigo
     FrmListadoLista.Show vbModal
     
     If TLista.Pin = True Then
        sSql = "UPDATE Candidato SET idorganizacion = '?', idlista = '?' WHERE idlista = ?"
        cmd.CommandText = SQLParams(sSql, TLista.IDORGANIZACION, TLista.IDLISTA, Trim(LblIDLista.Caption))
        cmd.Execute
        Call Actualizar(" WHERE Candidato.idlista = " & Val(Trim(LblIDLista.Caption)))
        Call PObj(Me, Blanquea)
        Call MoverCursor
    End If
     
  End If

End Sub

Private Sub CmdEdita_Click()
  GRABAR = 2
    
  Marca = RsA.Bookmark
  Call BotonesMantenimiento(False)
  Call BotonesGrabar(True)
  Call MoverCursor
  TxtCodigo.Locked = True
  TxtNombre.SetFocus
  CmdEdita.Enabled = False
  DataGrid1.Enabled = False
End Sub

Private Sub CmdEliminar_Click()

  If MsgBox("Seguro que desea eliminar el Candidato", 4, "Eliminar") = 6 Then
  
     Codigo = 0 & RsA!Codigo
     
     If RsC.State = adStateOpen Then RsC.Close
     sSql = "SELECT codigo FROM Candidato WHERE Codigo = '?' AND electo = '1' "
     RsC.Source = SQLParams(sSql, Codigo)
     RsC.Open
     If RsC.RecordCount <> 0 Then
        MsgBox ("El candidato esta electo")
        Exit Sub
     End If
     RsC.Close
     
     sSql = "DELETE FROM Candidato WHERE CODIGO = ?"
     cmd.CommandText = SQLParams(sSql, Codigo)
     cmd.Execute
     Call Actualizar(" WHERE Candidato.idlista = " & Val(Trim(LblIDLista.Caption)))
     OptSexo(0).Value = True
     ChkVerifica.Value = 2
     Call PVerifica
     If RsA.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
     End If
  End If
  
End Sub


Private Sub CmdGrabar_Click()
  Call Variables

  If Val(Trim(LblIDOrganizacion.Caption)) <= 0 Then
     MsgBox ("Ingrese Organizacion Politica")
     Exit Sub
  End If
  If Val(Trim(LblIDLista.Caption)) <= 0 Then
     MsgBox ("Ingrese Lista de la Organizacion Politica")
     Exit Sub
  End If
  
  If Trim(CboTipo.Text) = "" Then
     MsgBox ("Ingrese Tipo de Candidato")
     Exit Sub
  End If
  
  If Trim(CboEstado.Text) = "" Then
     MsgBox ("Ingrese Estado del Candidato")
     Exit Sub
  End If
  
  If Left(Trim(CboEstado.Text), 1) = "." Then
     If Len(Trim(TxtLE.Text)) < 8 Then
        MsgBox ("El documento de Indentidad Esta mal Escrito")
        Exit Sub
     End If
     If PRepetido = True Then TxtLE.SetFocus: Exit Sub
     ElseIf Left(Trim(CboEstado.Text), 1) <> "." Then
  End If
    
  If GRABAR = 1 Then
     sSql = "INSERT INTO Candidato (idlista, idorganizacion, idtipo, numero, " & _
     "nombre, apellidop, apellidom, le, sexo, ubigeo, idestado, " & _
     "observacion, ingreso, fechaingreso) VALUES " & _
     "('?','?','?','?','?','?','?','?','?','?','?','?','?',GETDATE())"
     cmd.CommandText = SQLParams(sSql, IDLISTA, IDORGANIZACION, IDTIPO, NUMERO, _
                       Nombre, APELLIDOP, APELLIDOM, LE, Sexo, Ubigeo, _
                       Estado, OBSERVACION, Glo.IDUSUARIO)
     cmd.Execute

    ElseIf GRABAR = 2 Then
     sSql = "UPDATE Candidato SET idtipo = '?', numero = '?', nombre = '?', apellidop = '?', " & _
     "apellidom = '?', le = '?', sexo = '?', ubigeo = '?', idestado = '?', " & _
     "edicion = '?', observacion = '?', fechaedicion = GETDATE() WHERE codigo = ? "
     cmd.CommandText = SQLParams(sSql, IDTIPO, NUMERO, Nombre, APELLIDOP, APELLIDOM, _
                       LE, Sexo, Ubigeo, Estado, Glo.IDUSUARIO, OBSERVACION, Codigo)
     cmd.Execute
  End If
 
  Call Actualizar(" WHERE Candidato.idlista = " & Val(Trim(LblIDLista.Caption)))
  If GRABAR = 2 And RsA.RecordCount <> 0 Then RsA.Bookmark = Marca

  Call PObj(Me, True, True)
  DataGrid1.Enabled = True

  TxtCodigo.Locked = True
  OptSexo(0).Value = True
  ChkVerifica.Value = 2
  Call PVerifica
  
  GRABAR = 1

  Call BotonesGrabar(False)
  Call BotonesMantenimiento(True)

  CboEstado.ListIndex = 0
  TxtLE.SetFocus
  
End Sub






Private Sub CmdPadron_Click()
  FrmPadron.Show vbModal
End Sub

Private Sub CmdProvincia_Click()
  If Val(Trim(LblIDRegion.Caption)) = 0 Then Exit Sub

  TConsulta.Pin = False
  TConsulta.Nombre = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.Nombre
  End If
End Sub

Private Sub CmdRevertir_Click()
  GRABAR = 1
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  DataGrid1.Enabled = True
  Call PObj(Me, True, True)
  OptSexo(0).Value = True
  ChkVerifica.Value = 2
  CboEstado.ListIndex = 0
  Call PVerifica
  If RsA.RecordCount = 0 Then
     Call BotonesMantenimiento(False)
  End If
End Sub
Private Sub CmdSale_Click()
  Unload Me
End Sub

Private Sub Command1_Click()
  Call PActualizaCandidatoTexto
End Sub

Private Sub Form_Load()

  Call Actualizar(" WHERE Candidato.idlista = " & TLista.IDLISTA)
  LblIDOrganizacion.Caption = TLista.IDORGANIZACION
  LblIDLista.Caption = TLista.IDLISTA
  LblTipo.Caption = TLista.TIPO
  LblIDTipo.Caption = TLista.IDTIPO
  
  If TLista.IDTIPO = "1" Then
     LblIDRegion.Caption = TLista.IDREGION
     LblRegion = TLista.Region
     LblRegion.Visible = True
     LblRegionE.Visible = True
     LblProvinciaE.Visible = True
     LblProvincia.Visible = True
     CmdProvincia.Visible = True
  End If
  Call LlenarRegistros
  GRABAR = 1
  Call BotonesMantenimiento(True)
  Call BotonesGrabar(False)
  Call PVerifica
  TxtCodigo.Locked = True
  If RsA.RecordCount = 0 Then
     Call BotonesGrabar(False)
     Call BotonesMantenimiento(False)
  End If
 
End Sub
Private Sub LlenarRegistros()
  Dim sTipo As String

  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT codigo, CASE WHEN le = '1' THEN '.' + nombre ELSE nombre END AS nombre " & _
  "FROM Clase ORDER BY nombre"
  RsC.Source = sSql: RsC.Open
  CboEstado.Clear
  If RsC.RecordCount > 0 Then RsC.MoveFirst
  For i = 0 To RsC.RecordCount - 1
      CboEstado.AddItem "" & RsC!Nombre
      CboEstado.ItemData(CboEstado.NewIndex) = "" & RsC!Codigo
      RsC.MoveNext
  Next i
  RsC.Close
  If CboEstado.ListCount <> 0 Then CboEstado.ListIndex = 0
  
  
  If Trim(LblIDTipo.Caption) = "1" Then sTipo = " WHERE TipoCandidato.regional = '1' "
  If Trim(LblIDTipo.Caption) = "2" Then sTipo = " WHERE TipoCandidato.provincial = '1' "
  If Trim(LblIDTipo.Caption) = "3" Then sTipo = " WHERE TipoCandidato.distrital = '1' "
  If RsC.State = adStateOpen Then RsC.Close
  sSql = "SELECT TipoCandidato.codigo AS codigo, TipoCandidato.nombre AS nombre " & _
  "FROM TipoCandidato " & sTipo & "ORDER BY TipoCandidato.nombre"
  RsC.Source = sSql: RsC.Open
  CboTipo.Clear
  If RsC.RecordCount > 0 Then RsC.MoveFirst
  For i = 0 To RsC.RecordCount - 1
      CboTipo.AddItem "" & RsC!Nombre
      CboTipo.ItemData(CboTipo.NewIndex) = "" & RsC!Codigo
      RsC.MoveNext
  Next i
  RsC.Close
  If CboTipo.ListCount <> 0 Then CboTipo.ListIndex = 0


End Sub



Public Sub BotonesMantenimiento(Estado As Boolean)
    CmdEdita.Enabled = Estado: CmdEliminar.Enabled = Estado
    'CmdBuscar.Enabled = Estado: CmdOrdenar.Enabled = Estado
   
   ' If Grabar = 1 Or Grabar = 2 Then
   '  ' CmdBuscar.Enabled = False
    ' Else
      'CmdBuscar.Enabled = True
  ' End If
End Sub



Private Sub Variables()

  Codigo = Val(Trim(TxtCodigo.Text))
  IDLISTA = Val(Trim(LblIDLista.Caption))
  IDORGANIZACION = Val(Trim(LblIDOrganizacion.Caption))
  NUMERO = Val(Trim(TxtNumero.Text))
  IDTIPO = CboTipo.ItemData(CboTipo.ListIndex)
  Nombre = PCaracter(Trim(TxtNombre.Text))
  APELLIDOP = PCaracter(Trim(TxtApellidoP.Text))
  APELLIDOM = PCaracter(Trim(TxtApellidoM.Text))
  LE = Trim(TxtLE.Text)
  If OptSexo(0).Value = True Then
     Sexo = 1
    ElseIf OptSexo(1).Value = True Then
     Sexo = 2
  End If
  If ChkVerifica.Value = 1 Then
     VERIFICA = 1
    ElseIf ChkVerifica.Value = 0 Then
     VERIFICA = 2
  End If
  
  
  
  
  If LblTipo.Caption = "REGIONAL" Then
     Ubigeo = (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
     String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & "00"
    Else
     Ubigeo = "000000"
   End If
   
   Estado = Val(Trim(LblIDEstado.Caption))
   OBSERVACION = Trim(TxtObservacion.Text)
   
End Sub
Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdRevertir.Enabled = Estado

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

On Error Resume Next
      If RsA.State = adStateOpen Then RsA.Close
      RsA.CursorType = adOpenStatic
      RsA.LockType = adLockReadOnly
      GRABAR = 1
On Error GoTo 0
End Sub
Private Sub Form_Resize()
  Call PosicionarControles
    If TxtLE.Visible = True Then TxtLE.SetFocus
End Sub





Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
 If Button = 1 Then
       CmdProvincia_Click
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
    End If
End Sub

Private Sub TxtApellidoM_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then TxtNombre.SetFocus
End Sub

Private Sub TxtApellidoP_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then TxtApellidoM.SetFocus
End Sub

Private Sub Actualizar(Optional sCriterio As String = "")
    '  On Error Resume Next

      If RsA.State = adStateOpen Then RsA.Close
      
      RsA.CursorType = adOpenDynamic
      RsA.LockType = adLockOptimistic
      
      sSql = "SELECT Candidato.codigo AS codigo, Candidato.idorganizacion AS idorganizacion, " & _
      "Candidato.numero as N, TipoCandidato.nombre AS tipo, " & _
      "Candidato.apellidop + ' ' + Candidato.apellidom + ', ' + Candidato.nombre AS nombrecompleto, " & _
      "Candidato.le AS le, Clase.nombre AS Estado,Ubigeo.provincia AS Provincia, Ubigeo.ubigeo AS ubigeo, " & _
      "Candidato.nombre AS Nombre, Candidato.apellidop AS Apellidop, Candidato.apellidom AS Apellidom, " & _
      "Candidato.sexo AS sexo, Candidato.idestado AS idestado, " & _
      "Candidato.observacion AS observacion, Candidato.idtipo AS idtipo " & _
      "FROM Candidato LEFT JOIN Ubigeo ON Candidato.ubigeo = Ubigeo.ubigeo " & _
      "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
      "LEFT JOIN TipoCandidato ON Candidato.idtipo = TipoCandidato.codigo " & _
      "? ORDER BY Candidato.numero "
      RsA.Source = SQLParams(sSql, sCriterio)
      RsA.Open
      Set DataGrid1.DataSource = RsA
      DataGrid1.Columns(0).Width = 0
      DataGrid1.Columns(1).Width = 0
      DataGrid1.Columns(2).Width = 400
      DataGrid1.Columns(3).Width = 1500
      DataGrid1.Columns(3).Locked = True
      DataGrid1.Columns(4).Caption = "Apellidos y Nombres"
      DataGrid1.Columns(4).Width = 4700
      DataGrid1.Columns(4).Locked = True
      DataGrid1.Columns(5).Caption = "LE/DNI"
      DataGrid1.Columns(5).Width = 1300
      DataGrid1.Columns(5).Locked = True
      DataGrid1.Columns(6).Width = 1300
      DataGrid1.Columns(6).Locked = True
      DataGrid1.Columns(7).Width = 1800
      DataGrid1.Columns(7).Locked = True
      DataGrid1.Columns(8).Width = 0
      DataGrid1.Columns(9).Width = 0
      DataGrid1.Columns(10).Width = 0
      DataGrid1.Columns(11).Width = 0
      
      DataGrid1.Columns(12).Width = 0
      DataGrid1.Columns(13).Width = 0
      DataGrid1.Columns(14).Width = 0
      DataGrid1.Columns(15).Width = 0

      
 
   'On Error GoTo 0


  
End Sub

Private Sub MoverCursor()
  If RsA.State = adStateClosed Then Exit Sub
  If RsA.RecordCount = 0 Then Exit Sub
  If RsA.EOF = True Then Exit Sub
  
   TxtCodigo.Text = "" & RsA!Codigo
   TxtNumero.Text = "" & RsA!N
   
   If Not IsNull(RsA!TIPO) = True Then
      CboTipo.Text = "" & Trim(RsA!TIPO)
     Else
      CboTipo.ListIndex = -1
   End If
   
   TxtNombre.Text = "" & RsA!Nombre
   TxtApellidoP.Text = "" & RsA!APELLIDOP
   TxtApellidoM.Text = "" & RsA!APELLIDOM
   TxtLE.Text = "" & RsA!LE
   
   If Trim("" & RsA!Ubigeo) <> "" Then
      LblIDProvincia.Caption = Mid(RsA!Ubigeo, 3, 2)
   End If
      
   LblProvincia.Caption = "" & RsA!Provincia
   

   If Not IsNull(RsA!Sexo) Then
      If RsA!Sexo = 1 Then OptSexo(0).Value = True
      If RsA!Sexo = 2 Then OptSexo(1).Value = True
   End If
   
   CboEstado.Text = "" & RsA!Estado
   LblIDEstado.Caption = "" & RsA!idestado
   
   TxtObservacion.Text = "" & RsA!OBSERVACION
   
End Sub

Private Sub PosicionarControles()
 ' FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 50

  'FraBuscar.Move FraBotones.Left, FraBotones.Top

End Sub

Function PRepetido() As Boolean
    PRepetido = False
    If RsC.State = adStateOpen Then RsC.Close
    LE = Trim(TxtLE.Text)
    sSql = "SELECT Candidato.le AS le, TipoOrganizacion.nombre AS tipo, " & _
    "Organizacion.denominacion AS denominacion, " & _
    "CASE WHEN Lista.idtipo = 1 THEN 'REGIONAL' WHEN Lista.idtipo = 2 THEN 'PROVINCIAL' " & _
    "WHEN Lista.idtipo = 3 THEN 'DISTRITAL' END AS lista, " & _
    "Ubigeo.region AS region, Ubigeo.provincia AS provincia, Ubigeo.distrito AS distrito, " & _
    "TipoProceso.nombre AS proceso " & _
    "FROM Candidato " & _
    "LEFT JOIN Organizacion ON Candidato.idorganizacion = Organizacion.codigo " & _
    "LEFT JOIN Lista ON Candidato.idlista = Lista.codigo " & _
    "LEFT JOIN Ubigeo ON Lista.ubigeo = ubigeo.ubigeo " & _
    "LEFT JOIN Clase ON Candidato.idestado = Clase.codigo " & _
    "LEFT JOIN TipoOrganizacion ON Organizacion.idtipo = TipoOrganizacion.codigo " & _
    "LEFT JOIN TipoProceso ON Lista.idproceso = TipoProceso.codigo " & _
    "WHERE Clase.le <> '0' AND LEN(Candidato.le) = 8 AND Candidato.le = '?' AND Lista.idproceso = '?' "
    RsC.Source = SQLParams(sSql, LE, Glo.idproceso)
    RsC.Open
    If RsC.RecordCount <> 0 Then
       If GRABAR = 1 Then
          MsgBox (RsC!Proceso & Chr(13) & Chr(13) & "El Candidato esta postulando para la Organizacion Politica: " & Chr(13) & _
          RsC!TIPO & " Denominado: " & RsC!DENOMINACION + Chr(13) & _
          "Para la Lista de Ambito " & RsC!Lista & " [" & RsC!Region & "-" & RsC!Provincia & "-" & _
          RsC!Distrito & "]" & Chr(13))
          PRepetido = True
         ElseIf GRABAR = 2 Then
          If RsC.RecordCount > 1 Then
             MsgBox ("El Candidato esta postulando para la Organizacion Politica " & RsC!TIPO & _
             " con Denominacion: " + Chr(13) + RsC!DENOMINACION + Chr(13) & _
             "Para la Lista de Ambito " & RsC!Lista & " de " & RsC!LUGAR)
             PRepetido = True
          End If
       End If
    End If
    RsC.Close

End Function



Private Sub PVerifica()
  If Trim(LblIDTipo.Caption) = "2" Or Trim(LblIDTipo.Caption) = "3" Then
     If RsA.RecordCount = 0 Then
        CboTipo.ListIndex = 0
       ElseIf RsA.RecordCount > 0 Then
        CboTipo.ListIndex = 1
     End If
     If CboTipo.Visible = True Then TxtLE.SetFocus
   ElseIf Trim(LblIDTipo.Caption) = "1" Then
     If RsA.RecordCount = 0 Then
        CboTipo.ListIndex = 0
       ElseIf RsA.RecordCount = 1 Then
        CboTipo.ListIndex = 1
       ElseIf RsA.RecordCount >= 2 Then
         RsA.MoveLast
         If Trim("" & RsA!TIPO) = "Vice Presidente" Then CboTipo.ListIndex = 2
         If Trim("" & RsA!TIPO) = "Accesitario" Then CboTipo.ListIndex = 2
         If Trim("" & RsA!TIPO) = "Consejero" Then CboTipo.ListIndex = 3
     End If
     
  End If
  If CboEstado.ListCount <> 0 Then CboEstado.ListIndex = 0
End Sub

Private Sub PActualizaCandidato()
 'If Cn2.State = adStateClosed Then Exit Sub
    Dim strDNI As String
    strDNI = Trim$(TxtLE.Text)
    Dim objPadron As clsPadron
    Set objPadron = New clsPadron
    objPadron.Consulta strDNI
    If objPadron.Ubicado = True Then
        TxtNumero.Text = RsA.RecordCount
        TxtNombre.Text = "" & objPadron.Nombre
        TxtApellidoP.Text = "" & objPadron.ApellidoPaterno
        TxtApellidoM.Text = "" & objPadron.ApellidoMaterno
        If objPadron.Sexo = 1 Then OptSexo(0).Value = True
        If objPadron.Sexo = 2 Then OptSexo(1).Value = True
        ChkVerifica.Value = 1
        CmdGrabar.SetFocus
     ChkVerifica.Value = 1
     CmdGrabar.SetFocus
     Else
     MsgBox ("no encontrado")
  End If
  
End Sub
Private Sub PActualizaCandidatoTexto()
        Dim ATexto
        If Cn2.State = adStateClosed Then Exit Sub
        ATexto = Trim(TxtDetalle.Text)
        If Trim(ATexto) = "" Then Exit Sub
        ATexto = Split(Trim(TxtDetalle.Text), ".")
        
    
    
    For i = LBound(ATexto) To UBound(ATexto)
    
        If RsPadron.State = adStateOpen Then RsPadron.Close
        sSql = "SELECT nombre, apepat, apemat, codsex, numdle FROM Padron " & _
               "WHERE numdle = '?' "
        RsPadron.Source = SQLParams(sSql, Trim(ATexto(i)))
        RsPadron.Open

        If RsPadron.RecordCount <> 0 Then
           TxtNumero.Text = i
           TxtNombre.Text = "" & RsPadron!Nombre
           TxtApellidoP.Text = "" & RsPadron!apepat
           TxtApellidoM.Text = "" & RsPadron!apemat
           TxtLE.Text = "" & RsPadron!numdle
           
           If Not IsNull(RsPadron!codsex) Then
              If RsPadron!codsex = 1 Then OptSexo(0).Value = True
              If RsPadron!codsex = 2 Then OptSexo(1).Value = True
           End If

           CmdGrabar_Click
        End If
        RsPadron.Close
  
  Next i
End Sub

Private Sub TxtLE_KeyDown(KeyCode As Integer, Shift As Integer)
 If GRABAR = 0 Then Exit Sub
  If KeyCode = 13 Then
  

  
     Call PActualizaCandidato
  End If
End Sub



Private Sub TxtLE_KeyPress(KeyAscii As Integer)
KeyAscii = FNum(KeyAscii)
End Sub

Private Sub TxtNombre_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then CmdGrabar.SetFocus
End Sub

Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
 
  If KeyAscii = 13 Then CboTipo.SetFocus
   KeyAscii = FNum(KeyAscii)
End Sub
