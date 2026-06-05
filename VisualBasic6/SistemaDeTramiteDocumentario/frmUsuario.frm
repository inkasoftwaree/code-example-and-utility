VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmUsuario 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Usuario"
   ClientHeight    =   7140
   ClientLeft      =   2355
   ClientTop       =   2625
   ClientWidth     =   10575
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7140
   ScaleWidth      =   10575
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1140
      Left            =   60
      TabIndex        =   0
      Top             =   5940
      Width           =   10380
      Begin VB.CommandButton CmdSale 
         Appearance      =   0  'Flat
         Cancel          =   -1  'True
         Caption         =   "&Sale"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   9540
         Picture         =   "frmUsuario.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Salir"
         Top             =   60
         Width           =   800
      End
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&ditar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   900
         Picture         =   "frmUsuario.frx":1CCA
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton cmdBusca 
         Appearance      =   0  'Flat
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   4185
         Picture         =   "frmUsuario.frx":3994
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Buscar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton cmdElimina 
         Appearance      =   0  'Flat
         Caption         =   "Eliminar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   2550
         Picture         =   "frmUsuario.frx":485E
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton cmdCancela 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   1725
         Picture         =   "frmUsuario.frx":6528
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton cmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   75
         Picture         =   "frmUsuario.frx":81F2
         Style           =   1  'Graphical
         TabIndex        =   1
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   360
         Left            =   7050
         TabIndex        =   7
         Top             =   375
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   635
         ButtonWidth     =   609
         ButtonHeight    =   582
         Appearance      =   1
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   4
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "atras"
               Object.ToolTipText     =   "Ir al principio"
            EndProperty
            BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "atrasuno"
               Object.ToolTipText     =   "Retroceder un registro"
            EndProperty
            BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "adelanteuno"
               Object.ToolTipText     =   "Avanzar un registro"
            EndProperty
            BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "adelante"
               Object.ToolTipText     =   "Al final"
            EndProperty
         EndProperty
         BorderStyle     =   1
         MouseIcon       =   "frmUsuario.frx":9EBC
      End
   End
   Begin TabDlg.SSTab sst 
      Height          =   5865
      Left            =   90
      TabIndex        =   9
      Top             =   60
      Width           =   10440
      _ExtentX        =   18415
      _ExtentY        =   10345
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   0
      TabCaption(0)   =   "Detalle"
      TabPicture(0)   =   "frmUsuario.frx":BB96
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label10"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label16"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label24"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label13"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "ImgFoto"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label4"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label3"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label2"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label6"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label8"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label5"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "DataGrid1"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "TxtFechaNacimiento"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "cboEstadoCivil"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Frame1"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "cmdTelefono"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "CmdEliminaTelefono"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtDNI"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "txtEmail2"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtApellidom"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtApellidop"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "TxtEmail1"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "TxtNombre"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "CmdBorrar"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "CmdAbrir"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "TxtCodigo"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "TxtWeb"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtDireccion"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).ControlCount=   30
      TabCaption(1)   =   "Parametros"
      TabPicture(1)   =   "frmUsuario.frx":BBB2
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label19"
      Tab(1).Control(1)=   "Label15"
      Tab(1).Control(2)=   "Label9"
      Tab(1).Control(3)=   "Label18"
      Tab(1).Control(4)=   "Label11"
      Tab(1).Control(5)=   "Label20"
      Tab(1).Control(6)=   "Label12"
      Tab(1).Control(7)=   "Label14"
      Tab(1).Control(8)=   "cboContrato"
      Tab(1).Control(9)=   "cboProfesion"
      Tab(1).Control(10)=   "cboCargo"
      Tab(1).Control(11)=   "cboSubArea"
      Tab(1).Control(12)=   "cboArea"
      Tab(1).Control(13)=   "txtFechaExpiracion"
      Tab(1).Control(14)=   "chkActivo"
      Tab(1).Control(15)=   "txtUsuario"
      Tab(1).Control(16)=   "txtClave"
      Tab(1).ControlCount=   17
      TabCaption(2)   =   "Lista"
      TabPicture(2)   =   "frmUsuario.frx":BBCE
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "drgBusca"
      Tab(2).ControlCount=   1
      Begin VB.TextBox txtClave 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -73380
         MaxLength       =   100
         TabIndex        =   29
         Tag             =   "Dato"
         Top             =   780
         Width           =   1395
      End
      Begin VB.TextBox txtUsuario 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74910
         MaxLength       =   100
         TabIndex        =   28
         Tag             =   "Dato"
         Top             =   780
         Width           =   1455
      End
      Begin VB.CheckBox chkActivo 
         Caption         =   "Activo"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   -67980
         TabIndex        =   27
         Tag             =   "Dato"
         Top             =   3120
         Width           =   1140
      End
      Begin VB.TextBox txtDireccion 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   870
         Left            =   60
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   26
         Tag             =   "Dato"
         Top             =   3120
         Width           =   8835
      End
      Begin VB.TextBox TxtWeb 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   6975
         MaxLength       =   100
         TabIndex        =   25
         Tag             =   "Dato"
         Top             =   1575
         Width           =   3400
      End
      Begin VB.TextBox TxtCodigo 
         BackColor       =   &H00000000&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1620
         TabIndex        =   24
         Tag             =   "Dato"
         Top             =   300
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.CommandButton CmdAbrir 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   9600
         Picture         =   "frmUsuario.frx":BBEA
         Style           =   1  'Graphical
         TabIndex        =   23
         Tag             =   "Dato"
         ToolTipText     =   "Abrir archivo para la foto"
         Top             =   2025
         Width           =   330
      End
      Begin VB.CommandButton CmdBorrar 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   9975
         Picture         =   "frmUsuario.frx":BF74
         Style           =   1  'Graphical
         TabIndex        =   22
         Tag             =   "Dato"
         ToolTipText     =   "Borrar foto"
         Top             =   2025
         Width           =   330
      End
      Begin VB.TextBox TxtNombre 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         MaxLength       =   100
         TabIndex        =   21
         Tag             =   "Dato"
         Top             =   780
         Width           =   3400
      End
      Begin VB.TextBox TxtEmail1 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         MaxLength       =   100
         TabIndex        =   20
         Tag             =   "Dato"
         Top             =   1575
         Width           =   3400
      End
      Begin VB.TextBox txtApellidop 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   3525
         MaxLength       =   100
         TabIndex        =   19
         Tag             =   "Dato"
         Top             =   780
         Width           =   3400
      End
      Begin VB.TextBox txtApellidom 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   6975
         MaxLength       =   100
         TabIndex        =   18
         Tag             =   "Dato"
         Top             =   780
         Width           =   3400
      End
      Begin VB.TextBox txtEmail2 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   3525
         MaxLength       =   100
         TabIndex        =   17
         Tag             =   "Dato"
         Top             =   1575
         Width           =   3400
      End
      Begin VB.TextBox txtDNI 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   75
         MaxLength       =   8
         TabIndex        =   16
         Tag             =   "Dato"
         Top             =   2340
         Width           =   1305
      End
      Begin VB.CommandButton CmdEliminaTelefono 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   1140
         Picture         =   "frmUsuario.frx":C2FE
         Style           =   1  'Graphical
         TabIndex        =   15
         Tag             =   "Dato"
         ToolTipText     =   "Eliminar teléfono"
         Top             =   4020
         Width           =   330
      End
      Begin VB.CommandButton cmdTelefono 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1500
         Picture         =   "frmUsuario.frx":C688
         Style           =   1  'Graphical
         TabIndex        =   14
         Tag             =   "Dato"
         ToolTipText     =   "Agregar teléfono"
         Top             =   4020
         Width           =   330
      End
      Begin VB.Frame Frame1 
         Caption         =   "Sexo"
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   6450
         TabIndex        =   11
         Top             =   2025
         Width           =   2415
         Begin VB.OptionButton optSexo 
            Caption         =   "Varon"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   0
            Left            =   75
            MaskColor       =   &H00000000&
            TabIndex        =   13
            Tag             =   "Dato"
            Top             =   300
            Value           =   -1  'True
            Width           =   950
         End
         Begin VB.OptionButton optSexo 
            Caption         =   "Dama"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   1
            Left            =   1050
            MaskColor       =   &H00000000&
            TabIndex        =   12
            Tag             =   "Dato"
            Top             =   300
            Width           =   950
         End
      End
      Begin Documento.cCbo cboEstadoCivil 
         Height          =   375
         Left            =   3510
         TabIndex        =   10
         Top             =   2340
         Width           =   2805
         _ExtentX        =   4948
         _ExtentY        =   661
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataGridLib.DataGrid drgBusca 
         Bindings        =   "frmUsuario.frx":CA12
         Height          =   5415
         Left            =   -74925
         TabIndex        =   30
         Top             =   375
         Width           =   10215
         _ExtentX        =   18018
         _ExtentY        =   9551
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   13892606
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   40
         TabAction       =   2
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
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
      Begin MSComCtl2.DTPicker TxtFechaNacimiento 
         Height          =   360
         Left            =   1440
         TabIndex        =   31
         Tag             =   "Dato"
         Top             =   2340
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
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
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   60555267
         CurrentDate     =   38693.6228125
         MinDate         =   -108750
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "frmUsuario.frx":CA27
         Height          =   1380
         Left            =   60
         TabIndex        =   32
         Top             =   4380
         Width           =   10305
         _ExtentX        =   18177
         _ExtentY        =   2434
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   64
         ForeColor       =   16777215
         HeadLines       =   1
         RowHeight       =   16
         TabAction       =   2
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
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
      Begin MSComCtl2.DTPicker txtFechaExpiracion 
         Height          =   360
         Left            =   -70050
         TabIndex        =   33
         Top             =   3060
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   635
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   60555267
         CurrentDate     =   38497
      End
      Begin Documento.cCbo cboArea 
         Height          =   420
         Left            =   -74910
         TabIndex        =   34
         Top             =   1485
         Width           =   10185
         _ExtentX        =   17965
         _ExtentY        =   741
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Documento.cCbo cboSubArea 
         Height          =   420
         Left            =   -74910
         TabIndex        =   35
         Top             =   2250
         Width           =   10185
         _ExtentX        =   17965
         _ExtentY        =   741
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Documento.cCbo cboCargo 
         Height          =   420
         Left            =   -74910
         TabIndex        =   36
         Top             =   3060
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   741
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Documento.cCbo cboProfesion 
         Height          =   420
         Left            =   -74910
         TabIndex        =   37
         Top             =   3870
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   741
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Documento.cCbo cboContrato 
         Height          =   420
         Left            =   -67080
         TabIndex        =   58
         Top             =   765
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   741
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Foto"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   9060
         TabIndex        =   57
         Tag             =   "No"
         Top             =   2040
         Width           =   450
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Web"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6975
         TabIndex        =   56
         Tag             =   "No"
         Top             =   1320
         Width           =   435
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Fecha Nacimiento"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   1440
         TabIndex        =   55
         Tag             =   "No"
         Top             =   2040
         Width           =   1755
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Nombre"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   75
         TabIndex        =   54
         Tag             =   "No"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Direccion"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   75
         TabIndex        =   53
         Tag             =   "No"
         Top             =   2820
         Width           =   900
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Em@il 1"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   75
         TabIndex        =   52
         Tag             =   "No"
         Top             =   1275
         Width           =   765
      End
      Begin VB.Image ImgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1560
         Left            =   9060
         Stretch         =   -1  'True
         Tag             =   "Dato"
         Top             =   2460
         Width           =   1290
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Apellido materno"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6975
         TabIndex        =   51
         Tag             =   "No"
         Top             =   480
         Width           =   1635
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Apellido paterno"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3540
         TabIndex        =   50
         Tag             =   "No"
         Top             =   480
         Width           =   1590
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado Civil"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3510
         TabIndex        =   49
         Tag             =   "No"
         Top             =   2040
         Width           =   1140
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Em@il 2"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3540
         TabIndex        =   48
         Tag             =   "No"
         Top             =   1320
         Width           =   765
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DNI"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   75
         TabIndex        =   47
         Tag             =   "No"
         Top             =   2040
         Width           =   345
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Telefonos"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   75
         TabIndex        =   46
         Tag             =   "No"
         Top             =   4020
         Width           =   960
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Clave"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -73320
         TabIndex        =   45
         Tag             =   "No"
         Top             =   480
         Width           =   540
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74910
         TabIndex        =   44
         Tag             =   "No"
         Top             =   480
         Width           =   720
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Area"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74925
         TabIndex        =   43
         Tag             =   "No"
         Top             =   1980
         Width           =   900
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Expiración"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -70020
         TabIndex        =   42
         Tag             =   "No"
         Top             =   2760
         Width           =   990
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cargo"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74925
         TabIndex        =   41
         Tag             =   "No"
         Top             =   2745
         Width           =   570
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74925
         TabIndex        =   40
         Tag             =   "No"
         Top             =   1200
         Width           =   450
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Profesion"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74925
         TabIndex        =   39
         Tag             =   "No"
         Top             =   3570
         Width           =   900
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Contrato"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -67080
         TabIndex        =   38
         Tag             =   "No"
         Top             =   480
         Width           =   870
      End
   End
   Begin VB.Label lblCriterio 
      BackColor       =   &H00FFC0FF&
      Height          =   390
      Left            =   60
      TabIndex        =   8
      Top             =   7320
      Visible         =   0   'False
      Width           =   10215
   End
   Begin VB.Menu mnuMantenimiento 
      Caption         =   "Mantenimiento"
      Begin VB.Menu mnuArea 
         Caption         =   "Area"
      End
      Begin VB.Menu mnuSubArea 
         Caption         =   "SubArea"
      End
      Begin VB.Menu mnuTelefono 
         Caption         =   "Telefono"
      End
      Begin VB.Menu mnuEstadoCivil 
         Caption         =   "Estado Civil"
      End
      Begin VB.Menu mnuProfesion 
         Caption         =   "Profesion"
      End
      Begin VB.Menu mnuCargo 
         Caption         =   "Cargo"
      End
      Begin VB.Menu mnuContrato 
         Caption         =   "Contrato"
      End
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu mnuMensaje 
         Caption         =   "mnuMensaje"
      End
   End
End
Attribute VB_Name = "frmUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1
Private Rs As ADODB.Recordset
Private RsTelefono As ADODB.Recordset
Private objFunciones As ClsFunciones
Private bytAccion As Byte, strSql As String
Private strEmail As String
Private bolActivo As Boolean
Private Sub BotonesbytAccion(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    cmdBusca.Enabled = Estado
    
    BarraCursor.Enabled = Estado
    
    
End Sub

Private Sub cboArea_Click()
    
    If bolActivo = False Then Exit Sub
    cboSubArea.ID1 = cboArea.Codigo
    cboSubArea.EjecutaConsulta (comboSubArea)
    
End Sub




Private Sub cmdBusca_Click()
    
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.OpenBusca "frmBuscaUsuario", lblCriterio
    Set di = Nothing
    Set EventsHandler = Nothing
    
End Sub

Private Sub CmdEdita_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    
    
    txtUsuario.Enabled = False
    
    
    Edita (Rs!Codigo)
    drgBusca.Enabled = False
    sst.Tab = 0
    
    Call BotonesMantenimiento(False)
    Call BotonesbytAccion(True)
    CmdEdita.Enabled = False
    txtNombre.SetFocus
    bytAccion = 2
    
End Sub



Private Sub EventsHandler_RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)
    
    Select Case EventName
    Case "Salir"
        If EventArgs(1) = True Then
            bolActivo = False
            Dim ETablaUsada As ETipoTabla
            ETablaUsada = EventArgs(0)
            If ETablaUsada = EstadoCivil Then cboEstadoCivil.EjecutaConsulta (comboEstadoCivil)
            If ETablaUsada = Profesion Then cboProfesion.EjecutaConsulta (comboProfesion)
            If ETablaUsada = Cargo Then cboCargo.EjecutaConsulta (comboCargo)
            If ETablaUsada = Contrato Then cboContrato.EjecutaConsulta (comboContrato)
            bolActivo = True
        End If
    Case "Busca"
        lblCriterio.Caption = EventArgs(0)
        Actualiza lblCriterio.Caption
        sst.Tab = 2
    End Select
    
End Sub

Private Sub CmdAbrir_Click()
    
    Dim strResultado As String
    strResultado = CajaComun.DialogFile(Me.hwnd, Abrir, "Cargar Foto", "*.jpg", "", "", "")
    If strResultado <> "" And UCase(Right(strResultado, 3)) = "JPG" Then
        ImgFoto.Picture = LoadPicture(strResultado)
        ImgFoto.ToolTipText = strResultado
    End If
    
End Sub

Private Sub CmdBorrar_Click()
    
    Set ImgFoto = Nothing
    
End Sub

Public Sub Actualiza(ByVal strCriterio As String)
    
    Dim ObjUsuario As ClsUsuario
    Set ObjUsuario = New ClsUsuario
    Set Rs = ObjUsuario.Busca(strCriterio)
    Set drgBusca.DataSource = Rs
    With drgBusca
        
        .Columns(0).Width = 0
        
        .Columns(1).Caption = "Area"
        .Columns(1).Width = 2600
        .Columns(1).WrapText = True
        
        .Columns(2).Caption = "Sub Area"
        .Columns(2).Width = 3700
        .Columns(2).WrapText = True
        
        .Columns(3).Caption = "Nombre y apellidos"
        .Columns(3).Width = 3000
        .Columns(3).WrapText = True
        
        .Caption = Rs.RecordCount & " Registros"
    End With
    
    Set ObjUsuario = Nothing
End Sub

Private Sub CmdEliminaTelefono_Click()
    If RsTelefono.State = adStateClosed Then Exit Sub
    If RsTelefono.EOF = True Or RsTelefono.BOF = True Then Exit Sub
    InsertaTelefono 0, 0, 0, "XXXXXXXXXXXXXX", "XXXX", 0, "XXXXXXXXXXXXX", "XXXX", "XXXXXXXXXXXX", "XXXXX", "XXXXXXXXXXXXXXX", , 3
End Sub
Private Sub CmdElimina_Click()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    
    Dim ObjUsuario As ClsUsuario
    Set ObjUsuario = New ClsUsuario
    If ObjUsuario.Eliminar(Rs!Codigo) = True Then
        Actualiza lblCriterio.Caption
        bytAccion = 1
    End If
    Set ObjUsuario = Nothing
End Sub



Private Sub CmdGraba_Click()
    
    Dim ObjUsuario As ClsUsuario, intResultado As Integer
    Set ObjUsuario = New ClsUsuario
    
    intResultado = ObjUsuario.Actualiza(bytAccion, _
    Trim$(txtNombre.Text), Trim$(txtApellidop.Text), Trim$(txtApellidom.Text), _
    Trim$(txtDNI.Text), IIf(optSexo(0).Value = True, 1, 2), _
    Val(cboProfesion.Codigo), Val(cboEstadoCivil.Codigo), _
    Val(cboCargo.Codigo), Val(cboArea.Codigo), Val(cboSubArea.Codigo), Trim$(txtDireccion.Text), _
    Trim$(TxtEmail1.Text), Trim$(txtEmail2.Text), Trim$(TxtWeb.Text), _
    IIf(Not IsNull(TxtFechaNacimiento), "'" & Format(TxtFechaNacimiento.Value, "dd/MM/yyyy") & "'", "NULL"), _
    chkActivo.Value, Trim$(txtUsuario.Text), Trim$(txtClave.Text), _
    IIf(Not IsNull(txtFechaExpiracion), "'" & Format(txtFechaExpiracion.Value, "dd/MM/yyyy") & "'", "NULL"), _
    Val(cboContrato.Codigo), _
    RsTelefono, ImgFoto, Val(TxtCodigo.Text))
    
    If intResultado > 0 Then
        objFunciones.ActualizaObjeto Me, True, True
        
        optSexo(0).Value = True
        cboCargo.Codigo = 0
        cboArea.Codigo = 0
        cboEstadoCivil.Codigo = 0
        cboProfesion.Codigo = 0
        cboContrato.Codigo = 0
        CreaRecordSetTelefono
        TxtFechaNacimiento.Value = Date
        TxtFechaNacimiento.Value = Null
        txtFechaExpiracion.Value = Date
        txtNombre.SetFocus
        txtUsuario.Enabled = True
        
        Actualiza lblCriterio.Caption
        drgBusca.Enabled = True
        
        Call BotonesbytAccion(False)
        Call BotonesMantenimiento(True)
        
        mnuMensaje.Caption = "El registro fue guardado con exito": PopupMenu Mensaje, , Me.Width, 0
        bytAccion = 1
        
    End If
    
    Set ObjUsuario = Nothing
    
End Sub


Private Sub CmdCancela_Click()
    
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    objFunciones.ActualizaObjeto Me, True, True
    optSexo(0).Value = True
    cboCargo.Codigo = 0
    cboArea.Codigo = 0
    cboEstadoCivil.Codigo = 0
    cboProfesion.Codigo = 0
    cboContrato.Codigo = 0
    CreaRecordSetTelefono
    TxtFechaNacimiento.Value = Date
    TxtFechaNacimiento.Value = Null
    txtNombre.SetFocus
    txtUsuario.Enabled = True
    drgBusca.Enabled = True
    bytAccion = 1
    
End Sub


Private Sub CmdSale_Click()
    
    Unload Me
    Set frmUsuario = Nothing
    
End Sub

Private Sub CmdTelefono_Click()
    
    Dim objTelefono As FrmTelefono
    Set objTelefono = New FrmTelefono
    Set objTelefono.frmPrincipal_ = Me
    objTelefono.Show vbModal
    cmdTelefono.Enabled = False
    
End Sub

Public Sub InsertaTelefono(intIDPersonal As Integer, intIDTipo As Integer, _
    intCodigoPais As Integer, strPais As String, strCodigoPais As String, _
    intCodigoArea As Integer, strArea As String, strCodigoArea As String, _
    strTelefono As String, strAnexo As String, _
    strTipo As String, Optional intCodigo As Integer = 0, _
    Optional bytAccion_ As Byte = 1)
    
    
    If bytAccion_ <> 3 Then
        RsTelefono.AddNew
    End If
    
    RsTelefono("idpersonal") = intIDPersonal
    RsTelefono("idtipo") = intIDTipo
    RsTelefono("tipo") = strTipo
    RsTelefono("idpais") = intCodigoPais
    RsTelefono("pais") = strPais
    RsTelefono("codigopais") = strCodigoPais
    RsTelefono("idarea") = intCodigoArea
    RsTelefono("area") = strArea
    RsTelefono("codigoarea") = strCodigoArea
    RsTelefono("telefono") = strTelefono
    RsTelefono("anexo") = strAnexo
    
    If bytAccion_ <> 3 Then
        RsTelefono("codigo") = intCodigo
    End If
    
    RsTelefono("accion") = bytAccion_
    
    RsTelefono.Update
    
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    bolActivo = False
    
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    CreaRecordSetTelefono
    
    
    cboProfesion.EjecutaConsulta (comboProfesion)
    cboProfesion.Ancho 300
    
    cboEstadoCivil.EjecutaConsulta (comboEstadoCivil)
    
    cboCargo.EjecutaConsulta (comboCargo)
    cboCargo.Ancho 300
    
    cboContrato.EjecutaConsulta (comboContrato)
    cboContrato.Ancho 200
    
    cboArea.EjecutaConsulta (comboArea)
    cboArea.Ancho 200
    
    objFunciones.ActualizaObjeto Me, True, True
    optSexo(0).Value = True
    
    
    TxtFechaNacimiento.Value = Date
    txtFechaExpiracion.Value = Date
    TxtFechaNacimiento.Value = Null
    
    strEmail = "@jne.gob.pe"
    
    bytAccion = 1
    
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    
    bolActivo = True
End Sub


Public Sub Edita(intCodigo As Integer)
    
    Dim ObjUsuario As ClsUsuario, Rs As ADODB.Recordset
    Set ObjUsuario = New ClsUsuario
    Set Rs = ObjUsuario.Edita(intCodigo)
    
    TxtCodigo.Text = "" & Rs!Codigo
    
    
    txtNombre.Text = "" & Rs!Nombre
    txtApellidop.Text = "" & Rs!APELLIDOP
    txtApellidom.Text = "" & Rs!APELLIDOM
    
    cboCargo.Codigo = 0 & Rs!idcargo
  

    cboArea.Codigo = 0 & Rs!IDarea
    cboSubArea.Codigo = 0 & Rs!idsubarea
    cboEstadoCivil.Codigo = 0 & Rs!idestadocivil
    cboProfesion.Codigo = 0 & Rs!idprofesion
    cboContrato.Codigo = 0 & Rs!idcontrato
    txtDireccion.Text = "" & Rs!Direccion
    
    TxtEmail1.Text = LCase("" & Rs!EMAIL1)
    txtEmail2.Text = LCase("" & Rs!EMAIL2)
    
    TxtWeb.Text = "" & Rs!Web
    
    txtUsuario.Text = LCase("" & Rs!Usuario)
    txtClave.Text = LCase("" & Rs!Clave)
    
    txtDNI.Text = "" & Rs!DNI
    
    TxtFechaNacimiento.Value = "" & Rs!FechaNacimiento
    If Not IsNull(Rs!fechaexpiracion) Then
        txtFechaExpiracion.Value = "" & Rs!fechaexpiracion
    End If
    
    If IsNull(Rs!Activo) = False Then
        If Rs!Activo = True Then
            chkActivo.Value = 1
        ElseIf Rs!Activo = False Then
            chkActivo.Value = 0
        End If
    End If
    
    If Not IsNull(Rs!Sexo) Then
        If Rs!Sexo = "1" Then
            optSexo(0).Value = True
        Else
            optSexo(1).Value = True
        End If
    End If
    
    ObjUsuario.CargaImagen intCodigo, ImgFoto
    
    Dim Z As ADODB.Recordset, I As Integer
    Set Z = Rs("TELEFONO").Value
    
    If Z.RecordCount <> 0 Then
        
        Z.MoveFirst
        
        For I = 0 To Z.RecordCount - 1
            
            InsertaTelefono 0 & Z!Codigo, 0 & Z!IDtipo, 0 & Z!idpais, "" & Z!Pais, "" & Z!CodigoPais, _
            0 & Z!IDarea, "" & Z!Area, "" & Z!CodigoArea, "" & Z!Telefono, "" & Z!anexo, "" & Z!Tipo, _
            Z!ID, 2
            
            Z.MoveNext
            
        Next I
        
    End If
    
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If bytAccion = 2 Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
End Sub

Private Sub ImgFoto_Click()
    If ImgFoto.Picture = 0 Then Exit Sub
    FrmFoto.Picture = ImgFoto.Picture
    FrmFoto.Show vbModal
End Sub

Private Sub CreaRecordSetTelefono()
    
    Set RsTelefono = Nothing
    Set RsTelefono = New ADODB.Recordset
    RsTelefono.Fields.Append "idpersonal", adInteger
    RsTelefono.Fields.Append "idtipo", adInteger
    RsTelefono.Fields.Append "tipo", adVarChar, 50
    RsTelefono.Fields.Append "idpais", adInteger
    RsTelefono.Fields.Append "pais", adVarChar, 100
    RsTelefono.Fields.Append "codigopais", adVarChar, 4
    RsTelefono.Fields.Append "idarea", adInteger
    RsTelefono.Fields.Append "area", adVarChar, 100
    RsTelefono.Fields.Append "codigoarea", adVarChar, 4
    RsTelefono.Fields.Append "telefono", adVarChar, 20
    RsTelefono.Fields.Append "anexo", adVarChar, 5
    
    RsTelefono.Fields.Append "codigo", adInteger
    RsTelefono.Fields.Append "accion", adChar, 1
    RsTelefono.Open
    
    Set DataGrid1.DataSource = RsTelefono
    
    Dim sdfCodigo As New StdDataFormat 'formato
    Dim sdfTelefono As New StdDataFormat 'formato
    
    sdfCodigo.Type = fmtCustom
    sdfCodigo.Format = "0000"
    sdfTelefono.Type = fmtCustom
    sdfTelefono.Format = "# ### ####"
    
    DataGrid1.Columns(0).Width = 0
    DataGrid1.Columns(1).Width = 0
    DataGrid1.Columns(2).Caption = "Tipo"
    DataGrid1.Columns(2).Width = 2200
    
    DataGrid1.Columns(3).Width = 0
    
    DataGrid1.Columns(4).Caption = "Pais"
    DataGrid1.Columns(4).Width = 2000
    DataGrid1.Columns(5).Caption = ""
    DataGrid1.Columns(5).Width = 550
    Set DataGrid1.Columns(5).DataFormat = sdfCodigo
    
    DataGrid1.Columns(6).Width = 0
    DataGrid1.Columns(7).Caption = "Área"
    DataGrid1.Columns(7).Width = 2000
    DataGrid1.Columns(8).Caption = ""
    DataGrid1.Columns(8).Width = 550
    Set DataGrid1.Columns(8).DataFormat = sdfCodigo
    
    DataGrid1.Columns(9).Caption = "Teléfono"
    DataGrid1.Columns(9).Width = 1400
    Set DataGrid1.Columns(9).DataFormat = sdfTelefono
    
    DataGrid1.Columns(10).Caption = "Anexo"
    DataGrid1.Columns(10).Width = 800
    
    DataGrid1.Columns(11).Width = 0
    DataGrid1.Columns(12).Width = 0
    
End Sub

Private Sub mnuArea_Click()
    Dim frmArea As frmArea
    Set frmArea = New frmArea
    frmArea.Show vbModal
End Sub





Private Sub mnuCargo_Click()
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.Abrir "frmTipos", Cargo
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub

Private Sub mnuContrato_Click()
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.Abrir "frmTipos", Contrato
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub


Private Sub mnuEstadoCivil_Click()
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.Abrir "frmTipos", EstadoCivil
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub

Private Sub mnuProfesion_Click()
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.Abrir "frmTipos", Profesion
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub

Private Sub mnuSubArea_Click()
    Dim frmSubArea As frmSubArea
    Set frmSubArea = New frmSubArea
    frmSubArea.Show vbModal
End Sub


Private Sub mnuTelefono_Click()
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.Abrir "frmTipos", Telefono
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub



Private Sub txtApellidop_Validate(Cancel As Boolean)
    
    If Trim$(TxtEmail1.Text) = "" And Trim$(txtApellidop.Text) <> "" And Trim$(txtNombre.Text) <> "" Then
        TxtEmail1.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text)) & strEmail
        txtUsuario.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
        txtClave.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
    End If
    
End Sub


Private Sub txtDNI_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = 13 Then
        
        Dim objPadron As clsPadron
        Set objPadron = New clsPadron
        objPadron.Consulta Trim(txtDNI.Text)
        If objPadron.Ubicado = True Then
            txtNombre.Text = objPadron.Nombre
            txtApellidop.Text = objPadron.ApellidoPaterno
            txtApellidom.Text = objPadron.ApellidoMaterno
            TxtFechaNacimiento.Value = objPadron.FechaNacimientoDescripcion
            If objPadron.Sexo = "1" Then
                optSexo(0).Value = True
            ElseIf objPadron.Sexo = "2" Then
                optSexo(1).Value = True
            End If
        End If
        Set objPadron = Nothing
        
    End If
    
End Sub

Private Sub TxtNombre_Validate(Cancel As Boolean)
    If Trim$(TxtEmail1.Text) = "" And Trim$(txtApellidop.Text) <> "" And Trim$(txtNombre.Text) <> "" Then
        TxtEmail1.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text)) & strEmail
        txtUsuario.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
        txtClave.Text = LCase(Left(Trim(txtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
    End If
End Sub


