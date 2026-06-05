VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmPersonal 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Usuarios"
   ClientHeight    =   7380
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10395
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmPersonal2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   10395
   StartUpPosition =   1  'CenterOwner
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
      Left            =   75
      TabIndex        =   34
      Top             =   6150
      Width           =   10290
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
         Left            =   9450
         Picture         =   "FrmPersonal2.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   33
         ToolTipText     =   "Salir"
         Top             =   75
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
         Picture         =   "FrmPersonal2.frx":1CD6
         Style           =   1  'Graphical
         TabIndex        =   29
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
         Left            =   5025
         Picture         =   "FrmPersonal2.frx":39A0
         Style           =   1  'Graphical
         TabIndex        =   32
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
         Picture         =   "FrmPersonal2.frx":486A
         Style           =   1  'Graphical
         TabIndex        =   31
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
         Picture         =   "FrmPersonal2.frx":6534
         Style           =   1  'Graphical
         TabIndex        =   30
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
         Picture         =   "FrmPersonal2.frx":81FE
         Style           =   1  'Graphical
         TabIndex        =   28
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   75
         Width           =   800
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   360
         Left            =   7050
         TabIndex        =   35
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
         MouseIcon       =   "FrmPersonal2.frx":9EC8
      End
   End
   Begin TabDlg.SSTab sst 
      Height          =   6000
      Left            =   75
      TabIndex        =   36
      Top             =   75
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   10583
      _Version        =   393216
      Tab             =   1
      TabHeight       =   520
      BackColor       =   0
      TabCaption(0)   =   "Datos Personales"
      TabPicture(0)   =   "FrmPersonal2.frx":BBA2
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label5(1)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label15(1)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label8"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label6"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label3"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label4"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "ImgFoto"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label7"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label13(1)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label24"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label16(1)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label1"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label16(0)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "LblFechaCreacion"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "LblFechaUltimoAcceso"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "LblNumeroLogeadas"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label16(2)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label16(3)"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "cboProfesion"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "TxtFechaNacimiento"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "cboEstadoCivil"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtDireccion"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "TxtWeb"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "TxtCodigo"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "CmdAbrir"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "CmdBorrar"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "TxtNombre"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "TxtEmail1"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtApellidop"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "txtApellidom"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "txtEmail2"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtDNI"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "txtOrden"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "txtTelefono1"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "txtTelefono2"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).ControlCount=   36
      TabCaption(1)   =   "Parametros"
      TabPicture(1)   =   "FrmPersonal2.frx":BBBE
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label14(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Label11"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Label18"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "Label12"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Label9"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "Label10"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "cboSubArea"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "cboCargo"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "txtFechaExpiracion"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "cboArea"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "chkActivo"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "txtUsuario"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "txtClave"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "chkExpediente"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Frame1"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).ControlCount=   15
      TabCaption(2)   =   "Lista"
      TabPicture(2)   =   "FrmPersonal2.frx":BBDA
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "DataGrid1"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin VB.Frame Frame1 
         Caption         =   "Por defectos"
         ForeColor       =   &H00000000&
         Height          =   2190
         Left            =   150
         TabIndex        =   54
         Top             =   3675
         Width           =   9915
         Begin Documento.cCbo cboDefectoExpediente 
            Height          =   390
            Left            =   1275
            TabIndex        =   22
            Top             =   750
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   688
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
         Begin Documento.cCbo cboDefectoEstado 
            Height          =   390
            Left            =   5700
            TabIndex        =   23
            Top             =   300
            Width           =   4140
            _ExtentX        =   7303
            _ExtentY        =   688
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
         Begin Documento.cCbo cboDefectoArea 
            Height          =   390
            Left            =   1275
            TabIndex        =   24
            Top             =   1200
            Width           =   8565
            _ExtentX        =   15108
            _ExtentY        =   688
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
         Begin Documento.cCbo cboPrivilegio 
            Height          =   390
            Left            =   1275
            TabIndex        =   25
            Tag             =   "Dato"
            Top             =   300
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   688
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
         Begin Documento.cCbo cboDefectoSubArea 
            Height          =   390
            Left            =   1275
            TabIndex        =   69
            Top             =   1650
            Width           =   8565
            _ExtentX        =   15108
            _ExtentY        =   688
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
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Sub Area"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   3
            Left            =   75
            TabIndex        =   70
            Top             =   1650
            Width           =   900
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Privilegio"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   2
            Left            =   75
            TabIndex        =   58
            Top             =   300
            Width           =   855
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Expediente"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   0
            Left            =   75
            TabIndex        =   57
            Top             =   750
            Width           =   1080
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Estado"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   0
            Left            =   4950
            TabIndex        =   56
            Top             =   300
            Width           =   675
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Area"
            ForeColor       =   &H00000000&
            Height          =   240
            Index           =   0
            Left            =   75
            TabIndex        =   55
            Top             =   1200
            Width           =   450
         End
      End
      Begin VB.CheckBox chkExpediente 
         Caption         =   "Estudio de Expedientes"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   345
         Left            =   6450
         TabIndex        =   67
         Tag             =   "Dato"
         Top             =   3375
         Width           =   3615
      End
      Begin VB.TextBox txtTelefono2 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -72000
         MaxLength       =   15
         TabIndex        =   11
         Tag             =   "Dato"
         Top             =   2700
         Width           =   2760
      End
      Begin VB.TextBox txtTelefono1 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74850
         MaxLength       =   15
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   2700
         Width           =   2760
      End
      Begin VB.TextBox txtClave 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   1800
         MaxLength       =   20
         TabIndex        =   20
         Tag             =   "Dato"
         Top             =   3075
         Width           =   1680
      End
      Begin VB.TextBox txtUsuario 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   150
         MaxLength       =   20
         TabIndex        =   21
         Tag             =   "Dato"
         Top             =   3075
         Width           =   1545
      End
      Begin VB.CheckBox chkActivo 
         Caption         =   "Activo"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   15
         Tag             =   "Dato"
         Top             =   450
         Width           =   1065
      End
      Begin VB.TextBox txtOrden 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74850
         MaxLength       =   8
         TabIndex        =   14
         Tag             =   "Dato"
         Top             =   4425
         Width           =   780
      End
      Begin VB.TextBox txtDNI 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -69120
         MaxLength       =   8
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   1320
         Width           =   1395
      End
      Begin VB.TextBox txtEmail2 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -72000
         MaxLength       =   80
         TabIndex        =   8
         Tag             =   "Dato"
         Top             =   2040
         Width           =   2760
      End
      Begin VB.TextBox txtApellidom 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -69120
         MaxLength       =   50
         TabIndex        =   3
         Tag             =   "Dato"
         Top             =   720
         Width           =   2800
      End
      Begin VB.TextBox txtApellidop 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -72000
         MaxLength       =   50
         TabIndex        =   2
         Tag             =   "Dato"
         Top             =   720
         Width           =   2800
      End
      Begin VB.TextBox TxtEmail1 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74880
         MaxLength       =   80
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   2040
         Width           =   2760
      End
      Begin VB.TextBox TxtNombre 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74880
         MaxLength       =   50
         TabIndex        =   1
         Tag             =   "Dato"
         Top             =   720
         Width           =   2800
      End
      Begin VB.CommandButton CmdBorrar 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   -65775
         Picture         =   "FrmPersonal2.frx":BBF6
         Style           =   1  'Graphical
         TabIndex        =   39
         Tag             =   "Dato"
         ToolTipText     =   "Borrar foto"
         Top             =   675
         Width           =   330
      End
      Begin VB.CommandButton CmdAbrir 
         Appearance      =   0  'Flat
         Height          =   330
         Left            =   -66150
         Picture         =   "FrmPersonal2.frx":BF80
         Style           =   1  'Graphical
         TabIndex        =   38
         Tag             =   "Dato"
         ToolTipText     =   "Abrir archivo para la foto"
         Top             =   675
         Width           =   330
      End
      Begin VB.TextBox TxtCodigo 
         BackColor       =   &H00000000&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -64425
         TabIndex        =   37
         Tag             =   "Dato"
         Top             =   450
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.TextBox TxtWeb 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -69120
         MaxLength       =   80
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   2040
         Width           =   2880
      End
      Begin VB.TextBox txtDireccion 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   795
         Left            =   -74850
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Tag             =   "Dato"
         Top             =   3375
         Width           =   9900
      End
      Begin Documento.cCbo cboEstadoCivil 
         Height          =   390
         Left            =   -72000
         TabIndex        =   5
         Top             =   1320
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   688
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
      Begin MSComCtl2.DTPicker TxtFechaNacimiento 
         Height          =   360
         Left            =   -74880
         TabIndex        =   4
         Tag             =   "Dato"
         Top             =   1320
         Width           =   2730
         _ExtentX        =   4815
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
         CustomFormat    =   "yyyy"
         DateIsNull      =   -1  'True
         Format          =   60424193
         CurrentDate     =   37180
         MinDate         =   -108750
      End
      Begin Documento.cCbo cboProfesion 
         Height          =   375
         Left            =   -69150
         TabIndex        =   12
         Top             =   2700
         Width           =   4215
         _ExtentX        =   7435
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
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "FrmPersonal2.frx":C30A
         Height          =   5520
         Left            =   -74925
         TabIndex        =   53
         Top             =   375
         Width           =   10080
         _ExtentX        =   17780
         _ExtentY        =   9737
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
            MarqueeStyle    =   4
            Size            =   298
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin Documento.cCbo cboArea 
         Height          =   390
         Left            =   150
         TabIndex        =   16
         Top             =   975
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   688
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
      Begin MSComCtl2.DTPicker txtFechaExpiracion 
         Height          =   360
         Left            =   8325
         TabIndex        =   19
         Top             =   2400
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   635
         _Version        =   393216
         Format          =   60424193
         CurrentDate     =   38497
      End
      Begin Documento.cCbo cboCargo 
         Height          =   390
         Left            =   150
         TabIndex        =   18
         Top             =   2325
         Width           =   4890
         _ExtentX        =   8625
         _ExtentY        =   688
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
         Height          =   390
         Left            =   150
         TabIndex        =   17
         Top             =   1725
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   688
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
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 2"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   3
         Left            =   -72000
         TabIndex        =   66
         Tag             =   "No"
         Top             =   2475
         Width           =   1050
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 1"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   2
         Left            =   -74850
         TabIndex        =   65
         Tag             =   "No"
         Top             =   2475
         Width           =   1050
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   64
         Tag             =   "No"
         Top             =   675
         Width           =   450
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Area"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   63
         Tag             =   "No"
         Top             =   1425
         Width           =   2655
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   62
         Tag             =   "No"
         Top             =   2775
         Width           =   720
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cargo"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   61
         Tag             =   "No"
         Top             =   2100
         Width           =   570
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Fecha de Expiración"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6225
         TabIndex        =   60
         Tag             =   "No"
         Top             =   2400
         Width           =   1980
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Clave"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   1800
         TabIndex        =   59
         Tag             =   "No"
         Top             =   2775
         Width           =   540
      End
      Begin VB.Label LblNumeroLogeadas 
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -70050
         TabIndex        =   52
         Tag             =   "Dato"
         Top             =   5115
         Width           =   5160
      End
      Begin VB.Label LblFechaUltimoAcceso 
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74850
         TabIndex        =   51
         Tag             =   "Dato"
         Top             =   5490
         Width           =   9960
      End
      Begin VB.Label LblFechaCreacion 
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -74850
         TabIndex        =   50
         Tag             =   "Dato"
         Top             =   5115
         Width           =   4725
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "&Orden"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   0
         Left            =   -74880
         MousePointer    =   14  'Arrow and Question
         TabIndex        =   49
         Tag             =   "No"
         Top             =   4200
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DNI"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -69120
         TabIndex        =   48
         Tag             =   "No"
         Top             =   1080
         Width           =   345
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Em@il 2"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -72000
         TabIndex        =   47
         Tag             =   "No"
         Top             =   1800
         Width           =   765
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Est Civil"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -72000
         TabIndex        =   46
         Tag             =   "No"
         Top             =   1080
         Width           =   780
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Apellido paterno"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -72000
         TabIndex        =   26
         Tag             =   "No"
         Top             =   480
         Width           =   1590
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Apellido materno"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -69120
         TabIndex        =   27
         Tag             =   "No"
         Top             =   480
         Width           =   1635
      End
      Begin VB.Image ImgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1350
         Left            =   -66150
         Stretch         =   -1  'True
         Tag             =   "Dato"
         Top             =   1065
         Width           =   1230
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Em@il 1"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74880
         TabIndex        =   45
         Tag             =   "No"
         Top             =   1800
         Width           =   765
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Direccion"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74850
         TabIndex        =   44
         Tag             =   "No"
         Top             =   3150
         Width           =   900
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Nombre"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74880
         TabIndex        =   0
         Tag             =   "No"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Nacimiento"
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
         Left            =   -74880
         TabIndex        =   43
         Tag             =   "No"
         Top             =   1080
         Width           =   1080
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Web"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -69120
         TabIndex        =   42
         Tag             =   "No"
         Top             =   1800
         Width           =   435
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Profesion"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -69150
         TabIndex        =   41
         Tag             =   "No"
         Top             =   2475
         Width           =   900
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Foto"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   -66150
         TabIndex        =   40
         Tag             =   "No"
         Top             =   450
         Width           =   450
      End
   End
   Begin VB.Label lblCriterio 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Height          =   240
      Left            =   225
      TabIndex        =   68
      Top             =   7725
      Width           =   75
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
Dim Rs As ADODB.Recordset
Dim objFunciones As ClsFunciones
Private bytAccion As Byte, strSQL As String
Private strEmail As String
Private bolActivo As Boolean
Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1

Private Sub cboDefectoArea_Click()
    If bolActivo = False Then Exit Sub
    
    cboDefectoSubArea.ID1 = cboDefectoArea.Codigo
    cboDefectoSubArea.EjecutaConsulta (comboSubArea)
End Sub

Private Sub EventsHandler_RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)
    Select Case EventName
    Case "Busca"
        If Trim$(EventArgs(0)) <> "" Then
            Actualiza EventArgs(0)
            lblCriterio.Caption = EventArgs(0)
            sst.Tab = 2
        End If
    End Select
End Sub
Private Sub BotonesbytAccion(Estado As Boolean)
    'CmdNuevo.Enabled = Not Estado
    'CmdGraba.Enabled = Not Estado
    cmdCancela.Enabled = Estado
End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)
    
    CmdEdita.Enabled = Estado: cmdElimina.Enabled = Estado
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
    di.OpenForm "frmBuscaPersonal"
    Set di = Nothing
    Set EventsHandler = Nothing
End Sub

Private Sub CmdEdita_Click()
    bytAccion = 2
    Call MoverCursor
    DataGrid1.Enabled = False
    sst.Tab = 0
    Call BotonesMantenimiento(False)
    Call BotonesbytAccion(True)
    CmdEdita.Enabled = False
    TxtNombre.SetFocus
End Sub


Private Sub CmdAbrir_Click()
    
    Dim strResultado As String
    strResultado = CajaComun.DialogFile(Me.hwnd, Abrir, "Cargar Foto", "*.jpg", "", "", "")
    If strResultado <> "" And UCase(Right(strResultado, 3)) = "JPG" Then
        ImgFoto.Picture = LoadPicture(strResultado)
        ImgFoto.ToolTipText = strResultado
    End If
    
    'FrmPrincipal.Cajacomun.ShowOpen
    'ImgFoto.Picture = LoadPicture(FrmPrincipal.Cajacomun.FileName)
    
End Sub

Private Sub CmdBorrar_Click()
    
    Set ImgFoto = Nothing
    
End Sub

Public Sub Actualiza(ByVal strCriterio As String)
    Dim ObjUsuario As ClsUsuario
    Set ObjUsuario = New ClsUsuario
    
    Set Rs = ObjUsuario.Busca(strCriterio)
    Set DataGrid1.DataSource = Rs
    With DataGrid1
        
        .Columns(0).Width = 0
        
        .Columns(1).Width = 0
        
        .Columns(2).Width = 0
        
        .Columns(3).Caption = "Nombre"
        .Columns(3).Width = 1900
        
        .Columns(4).Caption = "Apellido Paterno"
        .Columns(4).Width = 1900
        
        .Columns(5).Caption = "Apellido Materno"
        .Columns(5).Width = 1900
        
        .Columns(6).Caption = "Area"
        .Columns(6).Width = 4000
        
        .Columns(7).Caption = "Sub Area"
        .Columns(7).Width = 3000
        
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
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0
    End With
    
    Set ObjUsuario = Nothing
End Sub

Private Sub CmdElimina_Click()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    Dim ObjUsuario As ClsUsuario
    Set ObjUsuario = New ClsUsuario
    If ObjUsuario.Eliminar(0 & Rs!Codigo) = True Then
        Actualiza lblCriterio.Caption
        bytAccion = 1
    End If
    Set ObjUsuario = Nothing
    
End Sub

Private Sub CmdGraba_Click()
    
    Dim objUsuarios As ClsUsuario, bolResultado As Boolean
    Set objUsuarios = New ClsUsuario
    
    bolResultado = objUsuarios.Actualiza(bytAccion, _
    Trim$(TxtNombre.Text), Trim$(txtApellidop.Text), Trim$(txtApellidom.Text), _
    Trim$(txtDNI.Text), Val(cboProfesion.Codigo), _
    Val(cboEstadoCivil.Codigo), Val(cboCargo.Codigo), _
    Val(cboArea.Codigo), Val(cboSubArea.Codigo), Trim$(txtDireccion.Text), _
    Trim$(TxtEmail1.Text), Trim$(txtEmail2.Text), Trim$(TxtWeb.Text), _
    Trim$(txtTelefono1.Text), Trim$(txtTelefono2.Text), _
    IIf(Not IsNull(TxtFechaNacimiento), TxtFechaNacimiento.Value, "NULL"), _
    chkActivo.Value, chkExpediente.Value, Trim$(txtUsuario.Text), Trim$(txtClave.Text), _
    txtFechaExpiracion.Value, Val(txtOrden.Text), Val(cboDefectoExpediente.Codigo), _
    Val(cboDefectoEstado.Codigo), Val(cboDefectoArea.Codigo), Val(cboDefectoSubArea.Codigo), _
    Val(cboPrivilegio.Codigo), ImgFoto, Val(TxtCodigo.Text))
    
    If bolResultado = True Then
        objFunciones.ActualizaObjeto Me, True, True
        
        cboCargo.Codigo = 0
        cboArea.Codigo = 0
        cboEstadoCivil.Codigo = 0
        cboProfesion.Codigo = 0
        cboDefectoArea.Codigo = 0
        cboDefectoEstado.Codigo = 0
        cboDefectoExpediente.Codigo = 0
        
        TxtFechaNacimiento.Value = Date
        TxtFechaNacimiento.Value = Null
        txtFechaExpiracion.Value = Date + 30
        TxtNombre.SetFocus
        
        Call BotonesbytAccion(False)
        Call BotonesMantenimiento(True)
        Actualiza ""
        bytAccion = 1
        DataGrid1.Enabled = True
        
        mnuMensaje.Caption = "El registro fue guardado con exito": PopupMenu Mensaje, , Me.Width, 0
        
        
    End If
    
    Set objUsuarios = Nothing
    
End Sub

Private Sub CmdCancela_Click()
    
    bytAccion = 1
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    objFunciones.ActualizaObjeto Me, True, True
    cboCargo.Codigo = 0
    cboArea.Codigo = 0
    cboEstadoCivil.Codigo = 0
    cboProfesion.Codigo = 0
    cboDefectoArea.Codigo = 0
    cboDefectoEstado.Codigo = 0
    cboDefectoExpediente.Codigo = 0
    TxtFechaNacimiento.Value = Date
    TxtFechaNacimiento.Value = Null
    txtFechaExpiracion.Value = Date
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    TxtNombre.SetFocus
    
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set FrmPrincipal = Nothing
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub BarraCursor_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "atras":
        On Error Resume Next
        If Rs.BOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveFirst
        On Error GoTo 0
    Case "atrasuno":
        On Error Resume Next
        Rs.Move -1
        If Rs.BOF = True Then Rs.Move 1: mnuMensaje.Caption = "Llego al principio del fichero": PopupMenu Mensaje
        On Error GoTo 0
    Case "adelante":
        On Error Resume Next
        If Rs.EOF = True Then mnuMensaje.Caption = "No existen registros": PopupMenu Mensaje Else Rs.MoveLast
        On Error GoTo 0
    Case "adelanteuno":
        On Error Resume Next
        Rs.Move 1
        If Rs.EOF = True Then Rs.Move -1:  mnuMensaje.Caption = "Llego al final del fichero": PopupMenu Mensaje
        On Error GoTo 0
    End Select
End Sub

Private Sub Form_Load()

    bolActivo = False
    Set objFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    cboDefectoExpediente.EjecutaConsulta (comboExpediente)
    cboDefectoArea.EjecutaConsulta (comboArea)
    cboDefectoArea.Ancho 300
    cboDefectoEstado.EjecutaConsulta (comboEstado)
    
    
    cboProfesion.EjecutaConsulta (comboProfesion)
    cboProfesion.Ancho 300
    
    cboEstadoCivil.EjecutaConsulta (comboEstadoCivil)
    
    cboArea.EjecutaConsulta (comboArea)
    cboArea.Ancho 400
    
    cboCargo.EjecutaConsulta (comboCargo)
    cboCargo.Ancho 300
    
    cboPrivilegio.EjecutaConsulta (comboPrivilegio)
    cboPrivilegio.Ancho 300
    
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    
    TxtFechaNacimiento.Value = Date
    txtFechaExpiracion.Value = Date
    TxtFechaNacimiento.Value = Null
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("adelante").Image = "adelante"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    
    
    bytAccion = 1
    
    Actualiza ""
    Call BotonesMantenimiento(True)
    Call BotonesbytAccion(False)
    bolActivo = True
End Sub


Public Sub MoverCursor()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    TxtCodigo.Text = "" & Rs!Codigo
    
    
    TxtNombre.Text = "" & Rs!Nombre
    txtApellidop.Text = "" & Rs!APELLIDOP
    txtApellidom.Text = "" & Rs!APELLIDOM
    
    cboCargo.Codigo = 0 & Rs!idcargo
    
    cboArea.Codigo = 0 & Rs!IDArea
    cboSubArea.Codigo = 0 & Rs!IDSubArea
    cboEstadoCivil.Codigo = 0 & Rs!idestadocivil
    cboProfesion.Codigo = 0 & Rs!idprofesion
    
    cboDefectoExpediente.Codigo = 0 & Rs!IDTIPOEXPEDIENTE
    cboDefectoArea.Codigo = 0 & Rs!IDAREAENVIO
    cboDefectoSubArea.Codigo = 0 & Rs!IDdefectosubAREA
    cboDefectoEstado.Codigo = 0 & Rs!IDESTADO
    
    cboPrivilegio.Codigo = 0 & Rs!IDPRIVILEGIO
    
    txtDireccion.Text = "" & Rs!Direccion
    
    TxtEmail1.Text = LCase("" & Rs!EMAIL1)
    txtEmail2.Text = LCase("" & Rs!EMAIL2)
    
    txtTelefono1.Text = "" & Rs!TELEFONO1
    txtTelefono2.Text = "" & Rs!telefono2
    
    TxtWeb.Text = "" & Rs!Web
    
    txtUsuario.Text = LCase("" & Rs!Usuario)
    txtClave.Text = LCase("" & Rs!CLAVE)
    
    txtDNI.Text = "" & Rs!DNI
    
    If Not IsNull(Rs!FechaNacimiento) Then
        TxtFechaNacimiento.Value = "" & Rs!FechaNacimiento
    End If
    If Not IsNull(Rs!fechaexpiracion) Then
        txtFechaExpiracion.Value = "" & Rs!fechaexpiracion
    End If
    
    txtOrden.Text = "" & Rs!ORDEN
    
    If IsNull(Rs!Activo) = False Then
        If Rs!Activo = True Then
            chkActivo.Value = 1
        ElseIf Rs!Activo = False Then
            chkActivo.Value = 0
        End If
    End If
    
    If IsNull(Rs!asignacionexpediente) = False Then
        If Rs!asignacionexpediente = True Then
            chkExpediente.Value = 1
        ElseIf Rs!asignacionexpediente = False Then
            chkExpediente.Value = 0
        End If
    End If
    
    LblFechaCreacion.Caption = "Se creo el " & Rs!FechaIngreso
    
    Dim ObjUsuario As ClsUsuario
    Set ObjUsuario = New ClsUsuario
    
    ObjUsuario.CargaImagen Rs!Codigo, ImgFoto
    Set ObjUsuario = Nothing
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



Private Sub sst_DblClick()

End Sub

Private Sub txtApellidop_Validate(Cancel As Boolean)
    
    If Trim$(TxtEmail1.Text) = "" And Trim$(txtApellidop.Text) <> "" Then
        strEmail = "@jne.gob.pe"
        TxtEmail1.Text = LCase(Left(Trim(TxtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text)) & strEmail
        txtUsuario.Text = LCase(Left(Trim(TxtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
        txtClave.Text = LCase(Left(Trim(TxtNombre.Text), 1)) & LCase(Trim(txtApellidop.Text))
    End If
    
End Sub


Private Sub txtDNI_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = 13 Then
        
        Dim objPadron As clsPadron
        Set objPadron = New clsPadron
        objPadron.Consulta True, Trim(txtDNI.Text)
        If objPadron.Ubicado = True Then
            TxtNombre.Text = objPadron.Nombre
            txtApellidop.Text = objPadron.ApellidoPaterno
            txtApellidom.Text = objPadron.ApellidoMaterno
            TxtFechaNacimiento.Value = objPadron.FechaNacimientoDescripcion
        End If
        Set objPadron = Nothing
        
    End If
    
End Sub



Private Sub TxtOrden_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub
