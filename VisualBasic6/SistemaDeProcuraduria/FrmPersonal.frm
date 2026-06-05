VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmPersonal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Usuarios"
   ClientHeight    =   8010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11280
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPersonal.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8010
   ScaleWidth      =   11280
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraBotones 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   75
      TabIndex        =   21
      Top             =   6840
      Width           =   11160
      Begin VB.CommandButton CmdElimina 
         Appearance      =   0  'Flat
         Caption         =   "Eliminar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   3375
         Picture         =   "FrmPersonal.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   29
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdSalir 
         Appearance      =   0  'Flat
         Caption         =   "&Salir"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   10275
         Picture         =   "FrmPersonal.frx":2594
         Style           =   1  'Graphical
         TabIndex        =   28
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdCancela 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   1725
         Picture         =   "FrmPersonal.frx":345E
         Style           =   1  'Graphical
         TabIndex        =   27
         Tag             =   "Edita"
         ToolTipText     =   "Cancelar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdEdita 
         Appearance      =   0  'Flat
         Caption         =   "E&ditar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   900
         Picture         =   "FrmPersonal.frx":5128
         Style           =   1  'Graphical
         TabIndex        =   26
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   75
         Picture         =   "FrmPersonal.frx":6DF2
         Style           =   1  'Graphical
         TabIndex        =   25
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdBusca 
         Appearance      =   0  'Flat
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   2550
         Picture         =   "FrmPersonal.frx":8ABC
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Buscar"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   5520
         TabIndex        =   34
         Top             =   360
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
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
         MouseIcon       =   "FrmPersonal.frx":9986
      End
   End
   Begin VB.CommandButton CmdAbrir 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1650
      Picture         =   "FrmPersonal.frx":B660
      Style           =   1  'Graphical
      TabIndex        =   50
      Tag             =   "Dato"
      ToolTipText     =   "Abrir archivo para la foto"
      Top             =   2325
      Width           =   330
   End
   Begin VB.CommandButton CmdBorrar 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   2025
      Picture         =   "FrmPersonal.frx":B9EA
      Style           =   1  'Graphical
      TabIndex        =   49
      Tag             =   "Dato"
      ToolTipText     =   "Borrar foto"
      Top             =   2325
      Width           =   330
   End
   Begin VB.TextBox TxtTelefono 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   12
      TabIndex        =   42
      Tag             =   "Dato"
      Top             =   2700
      Width           =   2650
   End
   Begin VB.TextBox TxtEmail 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   80
      TabIndex        =   40
      Tag             =   "Dato"
      Top             =   3150
      Width           =   2650
   End
   Begin VB.CheckBox ChKActivo 
      Caption         =   "Activo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4500
      TabIndex        =   35
      Top             =   1875
      Width           =   1290
   End
   Begin VB.TextBox TxtOrden 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   5100
      MaxLength       =   3
      TabIndex        =   32
      Tag             =   "Dato"
      ToolTipText     =   "Jerarquia"
      Top             =   2250
      Width           =   555
   End
   Begin VB.ListBox LstPrivilegio 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   3300
      Left            =   7950
      Style           =   1  'Checkbox
      TabIndex        =   30
      Top             =   300
      Width           =   3165
   End
   Begin VB.TextBox TxtClave 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      IMEMode         =   3  'DISABLE
      Left            =   5550
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   525
      Width           =   2200
   End
   Begin VB.TextBox TxtUsuario 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   5550
      MaxLength       =   20
      TabIndex        =   10
      Tag             =   "Dato"
      Top             =   75
      Width           =   2200
   End
   Begin VB.TextBox TxtApellidoM 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   100
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   975
      Width           =   2650
   End
   Begin VB.TextBox TxtApellidoP 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   525
      Width           =   2650
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   75
      Width           =   2650
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   1650
      MaxLength       =   8
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   1875
      Width           =   1410
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   5100
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   2625
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Frame FraBuscar 
      BackColor       =   &H80000004&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1140
      Left            =   75
      TabIndex        =   14
      Top             =   7050
      Visible         =   0   'False
      Width           =   11160
      Begin VB.OptionButton OptB 
         BackColor       =   &H80000004&
         Caption         =   "&LE/DNI"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   4
         Left            =   2175
         TabIndex        =   45
         Top             =   450
         Value           =   -1  'True
         Width           =   1050
      End
      Begin VB.CommandButton CmdCancelar 
         Appearance      =   0  'Flat
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   10275
         Picture         =   "FrmPersonal.frx":BD74
         Style           =   1  'Graphical
         TabIndex        =   23
         ToolTipText     =   "Revertir Operacion"
         Top             =   75
         Width           =   800
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H80000004&
         Caption         =   "&Usuario"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   3
         Left            =   2175
         TabIndex        =   19
         Top             =   150
         Width           =   1050
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H80000004&
         Caption         =   "Apellido &Paterno"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   18
         Top             =   450
         Width           =   1950
      End
      Begin VB.TextBox TxtBuscar 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   360
         Left            =   3900
         TabIndex        =   17
         Top             =   600
         Width           =   3090
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H80000004&
         Caption         =   "&Nombre"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   75
         TabIndex        =   16
         Top             =   150
         Width           =   1095
      End
      Begin VB.OptionButton OptB 
         BackColor       =   &H80000004&
         Caption         =   "Apellido &Materno"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   75
         TabIndex        =   15
         Top             =   750
         Width           =   2010
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmPersonal.frx":DA3E
      Height          =   2775
      Left            =   75
      TabIndex        =   20
      Top             =   4050
      Width           =   11145
      _ExtentX        =   19659
      _ExtentY        =   4895
      _Version        =   393216
      AllowUpdate     =   -1  'True
      AllowArrows     =   -1  'True
      BackColor       =   13892606
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      TabAction       =   2
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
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
         MarqueeStyle    =   1
         Size            =   298
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComCtl2.DTPicker TxtFechaExpiracion 
      Height          =   360
      Left            =   6375
      TabIndex        =   38
      Top             =   975
      Width           =   1410
      _ExtentX        =   2487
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
      CustomFormat    =   "dddd dd MMMM 'de' yyyy"
      Format          =   20643841
      CurrentDate     =   37180
   End
   Begin MSComCtl2.DTPicker TxtFechaNacimiento 
      Height          =   360
      Left            =   1650
      TabIndex        =   46
      Top             =   1425
      Width           =   1485
      _ExtentX        =   2619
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
      CustomFormat    =   "dddd dd MMMM 'de' yyyy"
      Format          =   20643841
      CurrentDate     =   37180
   End
   Begin VB.Line Line2 
      DrawMode        =   1  'Blackness
      X1              =   7875
      X2              =   7875
      Y1              =   75
      Y2              =   3600
   End
   Begin VB.Line Line1 
      X1              =   4425
      X2              =   4425
      Y1              =   75
      Y2              =   3600
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Foto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   48
      Tag             =   "No"
      Top             =   2325
      Width           =   390
   End
   Begin VB.Image ImgFoto 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   1215
      Left            =   3225
      Stretch         =   -1  'True
      Tag             =   "Dato"
      Top             =   1425
      Width           =   1065
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha nacimiento"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   47
      Tag             =   "No"
      Top             =   1425
      Width           =   1545
   End
   Begin VB.Label LblFechaCreacion 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   75
      TabIndex        =   44
      Tag             =   "No"
      Top             =   3675
      Width           =   4350
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   43
      Tag             =   "No"
      Top             =   2700
      Width           =   720
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-m@il"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   41
      Tag             =   "No"
      Top             =   3150
      Width           =   645
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de expiración"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4500
      TabIndex        =   39
      Tag             =   "No"
      Top             =   975
      Width           =   1755
   End
   Begin VB.Label LblFechaUltimoAcceso 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   4500
      TabIndex        =   37
      Tag             =   "No"
      Top             =   3675
      Width           =   6660
   End
   Begin VB.Label LblNumeroLogeadas 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   4500
      TabIndex        =   36
      Tag             =   "No"
      Top             =   3300
      Width           =   3300
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Orden"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4500
      TabIndex        =   33
      Tag             =   "No"
      Top             =   2250
      Width           =   525
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Privilegios"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   7950
      TabIndex        =   31
      Tag             =   "No"
      Top             =   75
      Width           =   870
   End
   Begin VB.Label LblArea_ID 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   5025
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   1425
      Width           =   2790
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4500
      TabIndex        =   11
      Tag             =   "No"
      Top             =   525
      Width           =   465
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Usuario"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4500
      TabIndex        =   9
      Tag             =   "No"
      Top             =   75
      Width           =   660
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Paterno"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   2
      Tag             =   "No"
      Top             =   525
      Width           =   1425
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Apellido &Materno"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   4
      Tag             =   "No"
      Top             =   975
      Width           =   1455
   End
   Begin VB.Label LblDatos 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&D.N.I."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      MousePointer    =   14  'Arrow and Question
      TabIndex        =   6
      Tag             =   "No"
      Top             =   1875
      Width           =   495
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   0
      Tag             =   "No"
      Top             =   75
      Width           =   675
   End
   Begin VB.Label LblLocal 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Area"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   4500
      TabIndex        =   8
      Top             =   1425
      Width           =   405
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Grabar As Byte
Private objFunciones As ClsFunciones, Rs As ADODB.Recordset

Private Sub BarraCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "atras":
        On Error Resume Next
        If Rs.BOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveFirst
        On Error GoTo 0
    Case "atrasuno":
        On Error Resume Next
        Rs.Move -1
        If Rs.BOF = True Then Rs.Move 1: MnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
        On Error GoTo 0
    Case "adelante":
        On Error Resume Next
        If Rs.EOF = True Then MnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveLast
        On Error GoTo 0
    Case "adelanteuno":
        On Error Resume Next
        Rs.Move 1
        If Rs.EOF = True Then Rs.Move -1:  MnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
        On Error GoTo 0
    End Select
End Sub
Private Sub CmdAbrir_Click()
    Dim varResultado As String
    varResultado = CajaComun.DialogFile(Me.hwnd, Abrir, "Cargar Foto", "*.jpg", "", "", "")
    If varResultado <> "" And UCase(Right(varResultado, 3)) = "JPG" Then
        ImgFoto.Picture = LoadPicture(varResultado)
        ImgFoto.ToolTipText = varResultado
    End If
End Sub
Private Sub CmdBorrar_Click()
    ImgFoto.ToolTipText = ""
    Set ImgFoto = Nothing
End Sub

Private Sub cmdBusca_Click()
    FraBuscar.Visible = True
    FraBotones.Visible = False
    TxtBuscar.SetFocus
End Sub

Private Sub CmdCancelar_Click()
    FraBuscar.Visible = False
    FraBotones.Visible = True
End Sub

Private Sub MuestraUsuarios(Optional sCriterio As String = "")
    Dim ObjUsuarios As New ClsUsuario
    Set Rs = ObjUsuarios.MuestraUsuarios(sCriterio)
    Set ObjUsuarios = Nothing
    Set DataGrid1.DataSource = Rs
    
    With DataGrid1
        .Columns(0).Width = 0
        .Columns(1).Width = 5500
        .Columns(1).Caption = "Nombre Completo"
        .Columns(2).Width = 3000
        .Columns(2).Caption = "Area"
        .Columns(3).Width = 0
        .Columns(4).Width = 0
        .Columns(5).Width = 0
        .Columns(6).Width = 0
        .Columns(7).Width = 0
        .Columns(8).Width = 0
        .Columns(9).Width = 0
        .Columns(10).Width = 0
        
        .Columns(11).Width = 0
        .Columns(12).Width = 0
        .Columns(13).Width = 0
        .Columns(14).Width = 0
        .Columns(15).Width = 0
        .Columns(16).Width = 0
        .Columns(17).Width = 0
        
        .Columns(18).Width = 0
        .Columns(19).Width = 0
        .Columns(20).Width = 0
        .Columns(21).Width = 0
        .Columns(22).Width = 0
        .Columns(23).Width = 0
        .Columns(24).Width = 0
        
        .Columns(25).Width = 0
        .Columns(26).Width = 0
        .Columns(27).Width = 0
        .Columns(28).Width = 0
        .Columns(29).Width = 100
        .Columns(29).Caption = "Nº"
    End With
    
End Sub


Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: CmdElimina.Enabled = Estado
    cmdBusca.Enabled = Estado
    
    BarraCursor.Buttons("adelante").Enabled = Estado
    BarraCursor.Buttons("adelanteuno").Enabled = Estado
    BarraCursor.Buttons("atras").Enabled = Estado
    BarraCursor.Buttons("atrasuno").Enabled = Estado
    
    If Grabar = 2 Then
        cmdBusca.Enabled = False
    Else
        cmdBusca.Enabled = True
    End If
    
End Sub
Private Sub CmdEdita_Click()
    Grabar = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    TxtCodigo.Locked = True
    Call BotonesMantenimiento(False)
    Call BotonesGrabar(True)
    CmdEdita.Enabled = False
    
End Sub

Private Sub CmdElimina_Click()
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    Dim ObjUsuario As New ClsUsuario, varResultado As String
    varResultado = ObjUsuario.EliminarUsuario(0 & Rs!Codigo)
    If Trim(varResultado) = "" Then
        Call MuestraUsuarios
        Call BotonesMantenimiento(True)
        Call BotonesGrabar(False)
        Call objFunciones.ActualizaObjeto(Me, True, True)
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
    Else
        MsgBox (varResultado)
    End If
    
End Sub

Private Sub CmdGraba_Click()
    
    Dim ObjUsuario As New ClsUsuario, varResultado As String
    varResultado = ObjUsuario.ActualizaUsuario(Grabar, _
    Val(TxtOrden), _
    Trim(txtNombre.Text), _
    Trim(TxtApellidoP.Text), _
    Trim(TxtApellidoM.Text), _
    Trim(TxtLE.Text), _
    Val(LblArea_ID.Tag), _
    Trim(TxtUsuario.Text), _
    Trim(TxtClave.Text), _
    IIf(ChKActivo.Value = 1, "1", "0"), _
    Trim(TxtEmail.Text), _
    Trim(TxtTelefono.Text), _
    TxtFechaNacimiento.Value, _
    TxtFechaExpiracion.Value, _
    IIf(LstPrivilegio.Selected(0) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(1) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(2) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(3) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(4) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(5) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(6) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(7) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(8) = True, "1", "0"), _
    IIf(LstPrivilegio.Selected(9) = True, "1", "0"), IIf(LstPrivilegio.Selected(10) = True, "1", "0"), ImgFoto, _
    Val(TxtCodigo.Text))
    
    
    
    '                            "psistema, pedita, pelimina, pgraba, pcambio, pmensaje, " & _
    '"preporte, pexcel, pword, pseleccion
    
    Set ObjUsuario = Nothing
    If Trim(varResultado) = "" Then
        Call MuestraUsuarios
        DataGrid1.Enabled = True
        Call objFunciones.ActualizaObjeto(Me, True, True)
        TxtFechaNacimiento.Value = Date
        TxtFechaExpiracion.Value = Date + 30
        ChKActivo.Value = 1
        LstPrivilegio.Selected(0) = False
        LstPrivilegio.Selected(1) = False
        LstPrivilegio.Selected(2) = False
        LstPrivilegio.Selected(3) = False
        LstPrivilegio.Selected(4) = False
        LstPrivilegio.Selected(5) = False
        LstPrivilegio.Selected(6) = False
        LstPrivilegio.Selected(7) = False
        LstPrivilegio.Selected(8) = False
        LstPrivilegio.Selected(9) = False
        LstPrivilegio.Selected(10) = False
        Grabar = 1
        Call BotonesGrabar(False)
        Call BotonesMantenimiento(True)
    Else
        MsgBox (varResultado)
    End If
    
End Sub

Private Sub CmdCancela_Click()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    Call MoverCursor
    Dim objFunciones As New ClsFunciones
    Call objFunciones.ActualizaObjeto(Me, True, True)
    Set objFunciones = Nothing
    
    LstPrivilegio.Selected(0) = False
    LstPrivilegio.Selected(1) = False
    LstPrivilegio.Selected(2) = False
    LstPrivilegio.Selected(3) = False
    LstPrivilegio.Selected(4) = False
    LstPrivilegio.Selected(5) = False
    LstPrivilegio.Selected(6) = False
    LstPrivilegio.Selected(7) = False
    LstPrivilegio.Selected(8) = False
    LstPrivilegio.Selected(9) = False
    LstPrivilegio.Selected(10) = False
    TxtFechaNacimiento.Value = Date
    TxtFechaExpiracion.Value = Date + 30
    ChKActivo.Value = 1
    
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    Set FrmPersonal = Nothing
    
End Sub

Private Sub PosicionarControles()
    
    DataGrid1.Height = (Me.Height - DataGrid1.Top) - 1700
    FraBotones.Move DataGrid1.Left, DataGrid1.Top + DataGrid1.Height + 100, DataGrid1.Width
    FraBuscar.Move FraBotones.Left, FraBotones.Top
    
End Sub

Private Sub DataGrid1_HeadClick(ByVal ColIndex As Integer)
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    Rs.Sort = DataGrid1.Columns(ColIndex).DataField
    Rs.MoveFirst
    DataGrid1.Refresh
End Sub

Private Sub Form_Initialize()
    DataGrid1.Splits(0).Size = 650
    DataGrid1.Splits(0).AllowSizing = False
    DataGrid1.Splits(0).SizeMode = dbgExact
    If txtNombre.Visible = True Then txtNombre.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    LstPrivilegio.AddItem "Menu Mantenimiento"
    LstPrivilegio.AddItem "Editar documento"
    LstPrivilegio.AddItem "Eliminar documento"
    LstPrivilegio.AddItem "Grabar documento"
    LstPrivilegio.AddItem "Seguimiento"
    LstPrivilegio.AddItem "Mensajes"
    LstPrivilegio.AddItem "Reportes"
    LstPrivilegio.AddItem "Exportar a MS-Excel"
    LstPrivilegio.AddItem "Exportar a MS-Word"
    LstPrivilegio.AddItem "Seleccionar todos"
    LstPrivilegio.AddItem "Expedientes Constitucionales"
    
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    BarraCursor.Buttons("adelante").Image = "adelante"
    
    TxtFechaNacimiento.Value = Date
    TxtFechaExpiracion.Value = Date + 30
    ChKActivo.Value = 1
    
    Call MuestraUsuarios
    Call objFunciones.ActualizaObjeto(Me, True, True)
    
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGrabar.Enabled = Not Estado
    CmdCancela.Enabled = Estado
End Sub

Private Sub MoverCursor()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    TxtCodigo.Text = "" & Rs!Codigo
    txtNombre.Text = "" & Rs!Nombre
    TxtApellidoP.Text = "" & Rs!APELLIDOP
    TxtApellidoM.Text = "" & Rs!APELLIDOM
    TxtLE.Text = "" & Rs!LE
    LblArea_ID.Tag = "" & Rs!IDArea
    LblArea_ID.Caption = " " & Rs!Area
    LblArea_ID.ToolTipText = " " & Rs!Area
    
    TxtUsuario.Text = "" & Rs!Usuario
    
    Dim Objfu As New ClsFunciones
    
    
    TxtClave.Text = "" & Trim(Objfu.Desencripta("" & Rs!clave))
    TxtOrden.Text = "" & Rs!orden
    
    TxtEmail.Text = "" & Rs!Email
    TxtTelefono.Text = "" & Rs!Telefono
    
    If Not IsNull(Rs!Activo) Then
        If Rs!Activo = True Then ChKActivo.Value = 1
        If Rs!Activo = False Then ChKActivo.Value = 0
    End If
    
    LblFechaCreacion.Caption = " Creado el " & Rs!fechacreacion
    LblFechaUltimoAcceso.Caption = " Ingreso ultimamente el " & Rs!fechaultimoacceso
    LblNumeroLogeadas.Caption = " " & Rs!numerologeada & " logeadas"
    
    
    If Not IsNull(Rs!fechaexpiracion) Then
        TxtFechaExpiracion.Value = Rs!fechaexpiracion
    End If
    If Not IsNull(Rs!FechaNacimiento) Then
        TxtFechaNacimiento.Value = Rs!FechaNacimiento
    End If
    
    If Not IsNull(Rs!psistema) Then
        If Rs!psistema = True Then LstPrivilegio.Selected(0) = True
    End If
    
    If Not IsNull(Rs!PEdita) Then
        If Rs!PEdita = True Then LstPrivilegio.Selected(1) = True
    End If
    
    If Not IsNull(Rs!PElimina) Then
        If Rs!PElimina = True Then LstPrivilegio.Selected(2) = True
    End If
    If Not IsNull(Rs!PGraba) Then
        If Rs!PGraba = True Then LstPrivilegio.Selected(3) = True
    End If
    
    If Not IsNull(Rs!pcambio) Then
        If Rs!pcambio = True Then LstPrivilegio.Selected(4) = True
    End If
    
    If Not IsNull(Rs!PMensaje) Then
        If Rs!PMensaje = True Then LstPrivilegio.Selected(5) = True
    End If
    
    If Not IsNull(Rs!preporte) Then
        If Rs!preporte = True Then LstPrivilegio.Selected(6) = True
    End If
    
    If Not IsNull(Rs!pexcel) Then
        If Rs!pexcel = True Then LstPrivilegio.Selected(7) = True
    End If
    
    If Not IsNull(Rs!pword) Then
        If Rs!pword = True Then LstPrivilegio.Selected(8) = True
    End If
    
    If Not IsNull(Rs!pseleccion) Then
        If Rs!pseleccion = True Then LstPrivilegio.Selected(9) = True
    End If
    
    If Not IsNull(Rs!pexpediente) Then
        If Rs!pexpediente = True Then LstPrivilegio.Selected(10) = True
    End If
    
    
    Dim ObjUsuario As New ClsUsuario
    Call ObjUsuario.CargarImagen(0 & Rs!Codigo, ImgFoto)
    Set ObjUsuario = Nothing
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If Grabar = 2 Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            If Len(Trim(TxtCodigo.Text)) > 0 Then CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    Dim ObjSeguridad As New clsSeguridad
    Call ObjSeguridad.ActualizaParametros
    Set ObjSeguridad = Nothing
    If Rs.State = adStateOpen Then Rs.Close
    Set objFunciones = Nothing
    Set Rs = Nothing
    
End Sub

Private Sub Form_Resize()
    Call PosicionarControles
End Sub

Private Sub LblArea_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
        TConsulta.Pin = False
        Me.Visible = False
        TConsulta.Tabla = tblArea
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblArea_ID.Tag = TConsulta.ID
            LblArea_ID.Caption = TConsulta.Valor
            LblArea_ID.ToolTipText = TConsulta.Valor
        End If
        FrmPersonal.Show vbModal
    ElseIf Button = 2 Then
        LblArea_ID.Caption = 0
        LblArea_ID.Caption = ""
        LblArea_ID.Tag = ""
    End If
End Sub
Private Sub OptB_Click(Index As Integer)
    TxtBuscar.SetFocus
End Sub
Private Sub TxtApellidoP_Change()
    Dim varNombre As String, varApellidoPaterno As String
    If Trim(txtNombre.Text) <> "" Then
        varNombre = Left(Trim(txtNombre.Text), 1)
    End If
    If Trim(TxtApellidoP.Text) <> "" Then
        varApellidoPaterno = Trim(TxtApellidoP.Text)
    End If
    TxtUsuario.Text = LCase(varNombre & varApellidoPaterno)
End Sub
Private Sub TxtBuscar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If Trim(TxtBuscar.Text) = "" Then Exit Sub
        Dim varCriterio As String
        If OptB(0).Value = True Then varCriterio = " AND Personal.nombre LIKE '%" & Trim(TxtBuscar.Text) & "%' "
        If OptB(1).Value = True Then varCriterio = " AND Personal.Apellidop LIKE '%" & Trim(TxtBuscar.Text) & "%' "
        If OptB(2).Value = True Then varCriterio = " AND Personal.apellidom LIKE '%" & Trim(TxtBuscar.Text) & "%' "
        If OptB(3).Value = True Then varCriterio = " AND Personal.usuario LIKE '%" & Trim(TxtBuscar.Text) & "%' "
        If OptB(4).Value = True Then varCriterio = " AND Personal.le = '" & Trim(TxtBuscar.Text) & "' "
        Call MuestraUsuarios(varCriterio)
        FraBuscar.Visible = False
        FraBotones.Visible = True
        Call BotonesMantenimiento(True)
        If Rs.RecordCount = 0 Then
            MnuMensaje.Caption = "No se encontraron coincidencias": PopupMenu Mensaje:
            Call BotonesMantenimiento(False)
        End If
        TxtBuscar.Text = ""
    End If
End Sub
Private Sub TxtLE_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Dim ObjPadron As New ClsPadron, RTemp As ADODB.Recordset
        Set RTemp = ObjPadron.ListaPadron(Trim(TxtLE.Text))
        If RTemp.RecordCount > 0 Then
            txtNombre.Text = "" & RTemp!Nombre
            TxtApellidoP.Text = "" & RTemp!APELLIDOP
            TxtApellidoM.Text = "" & RTemp!APELLIDOM
            If Not IsNull(RTemp!FechaNacimiento) Then
                TxtFechaNacimiento.Value = RTemp!FechaNacimiento
            End If
        End If
        Set ObjPadron = Nothing
        Set RTemp = Nothing
    End If
End Sub

Private Sub TxtNombre_Change()
    Dim varNombre As String, varApellidoPaterno As String
    If Trim(txtNombre.Text) <> "" Then
        varNombre = Left(Trim(txtNombre.Text), 1)
    End If
    If Trim(TxtApellidoP.Text) <> "" Then
        varApellidoPaterno = Trim(TxtApellidoP.Text)
    End If
    TxtUsuario.Text = LCase(varNombre & varApellidoPaterno)
End Sub
