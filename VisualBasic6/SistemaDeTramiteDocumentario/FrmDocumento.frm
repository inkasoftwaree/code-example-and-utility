VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmDocumento 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7665
   ClientLeft      =   1290
   ClientTop       =   825
   ClientWidth     =   11205
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   Icon            =   "FrmDocumento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'Custom
   ScaleHeight     =   7665
   ScaleWidth      =   11205
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Tag             =   " "
   Begin VB.CommandButton cmdCabecera 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   10275
      Picture         =   "FrmDocumento.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   64
      Tag             =   "Graba"
      ToolTipText     =   "Ver Cabecera"
      Top             =   0
      Width           =   800
   End
   Begin VB.TextBox TxtRecurrente 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   200
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   2250
      Width           =   4515
   End
   Begin VB.TextBox TxtCodigo 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2925
      MaxLength       =   6
      TabIndex        =   53
      Tag             =   "Dato"
      Text            =   "0"
      Top             =   2025
      Visible         =   0   'False
      Width           =   1425
   End
   Begin MSComCtl2.DTPicker txtFechaIngreso 
      Height          =   360
      Left            =   75
      TabIndex        =   78
      Tag             =   "Dato"
      Top             =   900
      Width           =   2640
      _ExtentX        =   4657
      _ExtentY        =   635
      _Version        =   393216
      CustomFormat    =   "dd/MM/yyyy hh:mm:ss tt"
      Format          =   60882947
      CurrentDate     =   38622
   End
   Begin MSComctlLib.TreeView trvResultado 
      Height          =   1860
      Left            =   5775
      TabIndex        =   76
      Tag             =   "Nuevo"
      Top             =   2700
      Visible         =   0   'False
      Width           =   5355
      _ExtentX        =   9446
      _ExtentY        =   3281
      _Version        =   393217
      Indentation     =   529
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      HotTracking     =   -1  'True
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdReporte 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "&Reporte"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   5400
      Picture         =   "FrmDocumento.frx":1CD6
      Style           =   1  'Graphical
      TabIndex        =   74
      ToolTipText     =   "Imprimir Expediente"
      Top             =   5700
      Width           =   750
   End
   Begin VB.CommandButton cmdGrabaObservacion 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   10605
      Picture         =   "FrmDocumento.frx":39A0
      Style           =   1  'Graphical
      TabIndex        =   37
      Tag             =   "VerDetalles"
      ToolTipText     =   "Grabar"
      Top             =   4095
      Width           =   500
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
      Height          =   900
      Left            =   9525
      Picture         =   "FrmDocumento.frx":410A
      Style           =   1  'Graphical
      TabIndex        =   42
      TabStop         =   0   'False
      Tag             =   "Elimina"
      ToolTipText     =   "Eliminar registro"
      Top             =   5700
      Width           =   750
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
      Height          =   900
      Left            =   8700
      Picture         =   "FrmDocumento.frx":5DD4
      Style           =   1  'Graphical
      TabIndex        =   41
      Tag             =   "Edita"
      ToolTipText     =   "Cancelar"
      Top             =   5700
      Width           =   750
   End
   Begin VB.CommandButton cmdEdita 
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
      Height          =   900
      Left            =   7875
      Picture         =   "FrmDocumento.frx":7A9E
      Style           =   1  'Graphical
      TabIndex        =   40
      Tag             =   "Edita"
      ToolTipText     =   "Editar"
      Top             =   5700
      Width           =   750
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
      Height          =   900
      Left            =   7050
      Picture         =   "FrmDocumento.frx":9768
      Style           =   1  'Graphical
      TabIndex        =   39
      Tag             =   "Graba"
      ToolTipText     =   "Grabar"
      Top             =   5700
      Width           =   750
   End
   Begin VB.CommandButton CmdSalir 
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
      Height          =   900
      Left            =   10350
      Picture         =   "FrmDocumento.frx":B432
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Salir"
      Top             =   5700
      Width           =   750
   End
   Begin VB.Frame fraResponsable 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   1875
      Left            =   75
      TabIndex        =   45
      Tag             =   "VerDetalles"
      Top             =   5700
      Width           =   4455
      Begin Documento.cCbo cboEstadoEscrito 
         Height          =   390
         Left            =   1650
         TabIndex        =   61
         Tag             =   "No"
         Top             =   525
         Width           =   2715
         _extentx        =   4789
         _extenty        =   688
         fuente          =   "FrmDocumento.frx":D0FC
         fuente          =   "FrmDocumento.frx":D124
      End
      Begin Documento.cCbo cboEstadoExpediente 
         Height          =   390
         Left            =   1650
         TabIndex        =   62
         Tag             =   "No"
         Top             =   975
         Width           =   2715
         _extentx        =   4789
         _extenty        =   688
         fuente          =   "FrmDocumento.frx":D14C
         fuente          =   "FrmDocumento.frx":D174
      End
      Begin Documento.cCbo cboResponsableExpediente 
         Height          =   390
         Left            =   45
         TabIndex        =   63
         Tag             =   "No"
         Top             =   1485
         Width           =   4320
         _extentx        =   7620
         _extenty        =   688
         fuente          =   "FrmDocumento.frx":D19C
         fuente          =   "FrmDocumento.frx":D1C4
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000005&
         X1              =   -150
         X2              =   0
         Y1              =   300
         Y2              =   300
      End
      Begin VB.Label lblEtiquetaResponsableExpediente 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsable Expediente"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   45
         TabIndex        =   58
         Tag             =   "No"
         Top             =   1260
         Width           =   1770
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado Expediente"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   45
         TabIndex        =   57
         Tag             =   "No"
         Top             =   975
         Width           =   1350
      End
      Begin VB.Label LblEEstadoEscrito 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado Escrito"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   54
         Tag             =   "No"
         Top             =   525
         Width           =   1020
      End
      Begin VB.Label LblIDTiene 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "LblIDTiene"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3600
         TabIndex        =   52
         Top             =   2700
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label LblFechaRecepcionEscrito 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1650
         TabIndex        =   50
         Tag             =   "Dato"
         Top             =   300
         Width           =   75
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha recepción"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   49
         Tag             =   "No"
         Top             =   300
         Width           =   1170
      End
      Begin VB.Label LblResponsableEscrito 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1650
         TabIndex        =   48
         Tag             =   "Dato"
         Top             =   75
         Width           =   75
      End
      Begin VB.Label LblIDEstadoExpediente 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "LblIDEstadoExpediente"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1425
         TabIndex        =   46
         Top             =   2550
         Visible         =   0   'False
         Width           =   1965
      End
      Begin VB.Label lblEtiquetaResponsableEscrito 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsable Escrito"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   51
         Tag             =   "No"
         Top             =   75
         Width           =   1440
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H00400000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFFFFF&
         Height          =   980
         Left            =   0
         Top             =   900
         Width           =   4450
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00400040&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFFFFF&
         FillColor       =   &H00404040&
         Height          =   975
         Left            =   0
         Top             =   0
         Width           =   4455
      End
   End
   Begin VB.CommandButton CmdCargo 
      Appearance      =   0  'Flat
      Caption         =   "Cargo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   4575
      Picture         =   "FrmDocumento.frx":D1EC
      Style           =   1  'Graphical
      TabIndex        =   55
      ToolTipText     =   "Cargo de Documentos"
      Top             =   5670
      Width           =   750
   End
   Begin VB.CommandButton CmdNuevo 
      Appearance      =   0  'Flat
      Caption         =   "&Nuevo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   6225
      Picture         =   "FrmDocumento.frx":EEB6
      Style           =   1  'Graphical
      TabIndex        =   38
      Tag             =   "Graba"
      ToolTipText     =   "Nuevo Documento"
      Top             =   5700
      Width           =   750
   End
   Begin VB.TextBox txtEmail 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   4500
      MaxLength       =   100
      TabIndex        =   59
      Tag             =   "Dato"
      Top             =   7875
      Visible         =   0   'False
      Width           =   300
   End
   Begin VB.TextBox txtTelefono 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   9525
      MaxLength       =   15
      TabIndex        =   31
      Tag             =   "Dato"
      Top             =   2250
      Width           =   1575
   End
   Begin VB.CheckBox chkFax 
      BackColor       =   &H00000000&
      Caption         =   "FAX"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1170
      TabIndex        =   75
      Tag             =   "Dato"
      Top             =   2625
      Width           =   765
   End
   Begin Documento.cCbo cboTipoExpediente 
      Height          =   390
      Left            =   75
      TabIndex        =   1
      Tag             =   "Daton"
      Top             =   300
      Width           =   2715
      _extentx        =   4789
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10B80
      fuente          =   "FrmDocumento.frx":10BA8
   End
   Begin VB.TextBox TxtFolios 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1200
      MaxLength       =   5
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   1620
      Width           =   630
   End
   Begin VB.TextBox TxtAsunto 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   1680
      Left            =   75
      MaxLength       =   650
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   33
      Tag             =   "Dato"
      Top             =   2850
      Width           =   5640
   End
   Begin VB.TextBox TxtExpediente 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   2850
      MaxLength       =   4
      TabIndex        =   3
      Tag             =   "Daton"
      Top             =   300
      Width           =   885
   End
   Begin VB.TextBox TxtDireccion 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   550
      Left            =   6375
      MaxLength       =   200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   1420
      Width           =   4725
   End
   Begin VB.TextBox TxtCargo 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      MaxLength       =   100
      TabIndex        =   29
      Tag             =   "Dato"
      Top             =   2250
      Width           =   3675
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4650
      MaxLength       =   8
      TabIndex        =   27
      Tag             =   "Dato"
      Top             =   2250
      Width           =   1065
   End
   Begin VB.TextBox TxtEscritoLetra 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   675
      MaxLength       =   3
      TabIndex        =   16
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va la letra del escrito"
      Top             =   1620
      Width           =   435
   End
   Begin VB.TextBox TxtEscritoNumero 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   3
      TabIndex        =   15
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va el numero del escrito"
      Top             =   1620
      Width           =   585
   End
   Begin VB.TextBox TxtNumero 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4050
      MaxLength       =   30
      TabIndex        =   21
      Tag             =   "Dato"
      Top             =   1620
      Width           =   2250
   End
   Begin MSComCtl2.DTPicker TxtAño 
      Height          =   360
      Left            =   3675
      TabIndex        =   4
      Tag             =   "Daton"
      Top             =   300
      Width           =   840
      _ExtentX        =   1482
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
      CalendarBackColor=   0
      CalendarForeColor=   8453888
      CalendarTrailingForeColor=   16711680
      CustomFormat    =   "yyyy"
      Format          =   60882947
      UpDown          =   -1  'True
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin Documento.cCbo cboMateria 
      Height          =   390
      Left            =   4575
      TabIndex        =   7
      Tag             =   "Daton"
      Top             =   300
      Width           =   3300
      _extentx        =   5821
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10BD0
      fuente          =   "FrmDocumento.frx":10BF8
   End
   Begin Documento.cCbo cboRegion 
      Height          =   390
      Left            =   2850
      TabIndex        =   9
      Tag             =   "Daton"
      Top             =   900
      Width           =   2340
      _extentx        =   4128
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10C20
      fuente          =   "FrmDocumento.frx":10C48
   End
   Begin Documento.cCbo cboProvincia 
      Height          =   390
      Left            =   5250
      TabIndex        =   11
      Tag             =   "Daton"
      Top             =   900
      Width           =   2640
      _extentx        =   4657
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10C70
      fuente          =   "FrmDocumento.frx":10C98
   End
   Begin Documento.cCbo cboDistrito 
      Height          =   390
      Left            =   7950
      TabIndex        =   13
      Tag             =   "Daton"
      Top             =   900
      Width           =   3165
      _extentx        =   5583
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10CC0
      fuente          =   "FrmDocumento.frx":10CE8
   End
   Begin Documento.cCbo cboProcedencia 
      Height          =   390
      Left            =   4575
      TabIndex        =   5
      Tag             =   "Daton"
      Top             =   300
      Width           =   6540
      _extentx        =   11536
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10D10
      fuente          =   "FrmDocumento.frx":10D38
   End
   Begin Documento.cCbo cboDocumento 
      Height          =   390
      Left            =   1875
      TabIndex        =   20
      Tag             =   "Dato"
      Top             =   1620
      Width           =   2115
      _extentx        =   3731
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":10D60
      fuente          =   "FrmDocumento.frx":10D88
   End
   Begin VB.Frame fraEnvio 
      BackColor       =   &H00000000&
      Caption         =   "Enviar a ..."
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   915
      Left            =   4575
      TabIndex        =   65
      Top             =   6675
      Width           =   6585
      Begin VB.CommandButton cmdCancelaEnvio 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   650
         Left            =   5850
         Picture         =   "FrmDocumento.frx":10DB0
         Style           =   1  'Graphical
         TabIndex        =   82
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Cancela envio"
         Top             =   200
         Width           =   650
      End
      Begin VB.CommandButton cmdEnvia 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   650
         Left            =   5175
         Picture         =   "FrmDocumento.frx":11A7A
         Style           =   1  'Graphical
         TabIndex        =   72
         ToolTipText     =   "Enviar a otra Area"
         Top             =   200
         Width           =   650
      End
      Begin VB.Label lblEstado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1380
         TabIndex        =   71
         Tag             =   "Dato"
         Top             =   660
         Width           =   75
      End
      Begin VB.Label lblResponsable 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1380
         TabIndex        =   70
         Tag             =   "Dato"
         Top             =   435
         Width           =   75
      End
      Begin VB.Label lblArea 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1380
         TabIndex        =   69
         Tag             =   "Dato"
         Top             =   225
         Width           =   75
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   75
         TabIndex        =   68
         Tag             =   "No"
         Top             =   660
         Width           =   660
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsable"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   75
         TabIndex        =   67
         Tag             =   "No"
         Top             =   435
         Width           =   1215
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Area "
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   75
         TabIndex        =   66
         Tag             =   "No"
         Top             =   225
         Width           =   495
      End
   End
   Begin VB.TextBox txtObservacion 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1350
      Left            =   5775
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   35
      Tag             =   "VerDetalles"
      Top             =   2680
      Width           =   5310
   End
   Begin VB.TextBox txtNota 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   5775
      MaxLength       =   500
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   36
      Tag             =   "VerDetalles"
      Top             =   4095
      Width           =   4785
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1020
      Left            =   75
      TabIndex        =   56
      Top             =   4575
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   1799
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BorderStyle     =   0
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   13
      RowDividerStyle =   1
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   6.75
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
            LCID            =   10250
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
            LCID            =   10250
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin Documento.cCbo cboSubMateria 
      Height          =   390
      Left            =   7950
      TabIndex        =   79
      Tag             =   "Daton"
      Top             =   300
      Width           =   3150
      _extentx        =   5556
      _extenty        =   688
      fuente          =   "FrmDocumento.frx":12744
      fuente          =   "FrmDocumento.frx":1276C
   End
   Begin VB.Label lblProcedencia 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&PROCEDENCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4575
      TabIndex        =   81
      Top             =   0
      Width           =   1380
   End
   Begin VB.Label lblSubMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&SUB MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   7875
      TabIndex        =   80
      Top             =   0
      Width           =   1350
   End
   Begin VB.Label lblCodigoExpediente 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1725
      TabIndex        =   44
      Tag             =   "Dato"
      Top             =   2025
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&FECHA DE INGRESO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   77
      Tag             =   "No"
      Top             =   675
      Width           =   1920
   End
   Begin VB.Label lblMenu 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "?"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   2850
      TabIndex        =   73
      ToolTipText     =   "Siguiente número"
      Top             =   0
      UseMnemonic     =   0   'False
      Width           =   150
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5325
      TabIndex        =   10
      Tag             =   "No"
      Top             =   675
      Width           =   1080
   End
   Begin VB.Label lblTituloObservacion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&OBSERVACION"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4275
      TabIndex        =   34
      Tag             =   "VerDetalles"
      Top             =   2625
      Width           =   1410
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Email"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3750
      TabIndex        =   60
      Tag             =   "No"
      Top             =   7800
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TELÉFONO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   9525
      TabIndex        =   30
      Tag             =   "No"
      Top             =   1995
      Width           =   1035
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&FOLIO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1200
      TabIndex        =   17
      Tag             =   "No"
      Top             =   1365
      Width           =   600
   End
   Begin VB.Label lblMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4575
      TabIndex        =   6
      Top             =   0
      Width           =   885
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "D&IRECCIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5175
      TabIndex        =   22
      Tag             =   "No"
      Top             =   1365
      Width           =   1080
   End
   Begin VB.Label LblExpediente 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3075
      TabIndex        =   2
      Tag             =   "No"
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8025
      TabIndex        =   12
      Tag             =   "No"
      Top             =   675
      Width           =   960
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&REGIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2850
      TabIndex        =   8
      Tag             =   "No"
      Top             =   675
      Width           =   735
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&ASUNTO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   32
      Tag             =   "No"
      Top             =   2625
      Width           =   825
   End
   Begin VB.Label Recurrenter 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REC&URRENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   24
      Tag             =   "No"
      Top             =   1995
      Width           =   1260
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "D.N.I."
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4650
      TabIndex        =   26
      Tag             =   "No"
      Top             =   1995
      Width           =   570
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "C&ARGO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5775
      TabIndex        =   28
      Tag             =   "No"
      Top             =   1995
      Width           =   675
   End
   Begin VB.Label LblEscrito 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&ESCRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   14
      Tag             =   "No"
      Top             =   1365
      Width           =   870
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TIPO DOCUMENTO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1950
      TabIndex        =   19
      Tag             =   "No"
      Top             =   1365
      Width           =   1815
   End
   Begin VB.Label LblN 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      ForeColor       =   &H00808080&
      Height          =   240
      Left            =   4350
      TabIndex        =   47
      Tag             =   "No"
      Top             =   30
      Width           =   105
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&TIPO EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   0
      Tag             =   "No"
      Top             =   30
      Width           =   1770
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   240
      Left            =   0
      Top             =   1200
      Width           =   2775
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   690
      Left            =   -150
      Top             =   645
      Width           =   2940
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000005&
      FillColor       =   &H00404040&
      Height          =   1480
      Left            =   -675
      Top             =   -150
      Width           =   12000
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmDocumento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private objFunciones As ClsFunciones
Public Enum EAccion_
    Nada = 0
    Grabacion = 1
    Edicion = 2
    Eliminacion = 3
    VerEscrito = 4
End Enum
Public Accion  As EAccion_

Dim strSql As String
Private bolTermino As Boolean
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Const LVM_FIRST = &H1000&
Const LVM_HITTEST = LVM_FIRST + 18


Const TV_FIRST As Long = &H1100
Const TVM_GETNEXTITEM As Long = (TV_FIRST + 10)
Const TVM_DELETEITEM As Long = (TV_FIRST + 1)
Const TVGN_ROOT As Long = &H0
Const WM_SETREDRAW As Long = &HB


Private Const LB_SETTABSTOPS = &H192

Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1
Private Sub EventsHandler_RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)
    Select Case EventName
    Case "Area"
        Dim objMovimiento As clsMovimiento
        Set objMovimiento = New clsMovimiento
        objMovimiento.EnviaDocumento Val(EventArgs(0)), Val(EventArgs(2)), Val(EventArgs(4)), "", Val(TxtCodigo.Text)
        Set objMovimiento = Nothing
        
        lblArea.Tag = EventArgs(0)
        lblArea.Caption = EventArgs(1)
        lblResponsable.Tag = EventArgs(2)
        lblResponsable.Caption = EventArgs(3)
        lblEstado.Tag = EventArgs(4)
        lblEstado.Caption = EventArgs(5)
        
        Me.Visible = True
    End Select
End Sub
Private Sub cboDistrito_Click()
    If bolTermino = False Then Exit Sub
End Sub

Private Sub cboDocumento_Click()
    If bolTermino = False Then Exit Sub
End Sub

''Code by Lúcio Chaves (luciochaves@bol.com.br)
''This program needs a textbox ('Text1') on a form
'Private Const SHACF_AUTOAPPEND_FORCE_OFF = &H80000000
'Private Const SHACF_AUTOAPPEND_FORCE_ON = &H40000000
'Private Const SHACF_AUTOSUGGEST_FORCE_OFF = &H20000000
'Private Const SHACF_AUTOSUGGEST_FORCE_ON = &H10000000
'Private Const SHACF_DEFAULT = &H0
'Private Const SHACF_FILESYSTEM = &H1
'Private Const SHACF_URLHISTORY = &H2
'Private Const SHACF_URLMRU = &H4
'Private Const SHACF_USETAB = &H8
'Private Const SHACF_URLALL = (SHACF_URLHISTORY Or SHACF_URLMRU)
'Private Declare Sub SHAutoComplete Lib "shlwapi.dll" (ByVal hwndEdit As Long, ByVal dwFlags As Long)

'FIN DE AUTOCOMPLETAR

Private Sub cboEstadoEscrito_Click()
    If bolTermino = False Then Exit Sub
    If MsgBox("¿Desea actualizar el NUEVO Estado del Escrito?", vbYesNo) = vbYes Then
        Dim objDocumento As clsDocumento, intResultado As Integer
        Set objDocumento = New clsDocumento
        intResultado = objDocumento.ActualizaEstado(Val(TxtCodigo.Text), Val(cboEstadoEscrito.Codigo))
        Set objDocumento = Nothing
    Else
        cboEstadoEscrito.Retroceder
    End If
End Sub

Private Sub cboEstadoExpediente_Click()
    If bolTermino = False Then Exit Sub
    If MsgBox("¿Desea actualizar el NUEVO Estado del Expediente?", vbYesNo) = vbYes Then
        Dim objExpediente As clsExpediente, intResultado As Integer
        Set objExpediente = New clsExpediente
        intResultado = objExpediente.ActualizaEstado(Val(lblCodigoExpediente.Caption), Val(cboEstadoExpediente.Codigo))
        Set objExpediente = Nothing
    Else
        cboEstadoExpediente.Retroceder
    End If
End Sub

Private Sub cboMateria_Click()
    If bolTermino = False Then Exit Sub
    cboSubMateria.ID1 = cboMateria.Codigo
    cboSubMateria.EjecutaConsulta (comboSubMateria)
End Sub

Private Sub cboProcedencia_Click()
    If bolTermino = False Then Exit Sub
End Sub

Private Sub cboProvincia_Click()
    If bolTermino = False Then Exit Sub
    cboDistrito.ID1 = cboRegion.Codigo
    cboDistrito.ID2 = cboProvincia.Codigo
    cboDistrito.EjecutaConsulta (comboDistrito)
    
End Sub

Private Sub cboRegion_Click()
    If bolTermino = False Then Exit Sub
    cboProvincia.ID1 = cboRegion.Codigo
    cboProvincia.EjecutaConsulta (comboProvincia)
End Sub



Private Sub cboResponsableExpediente_Click()
    If bolTermino = False Then Exit Sub
    
    If MsgBox("¿Desea actualizar el NUEVO Responsable del Expediente?", vbYesNo) = vbYes Then
        
        Dim objExpediente As clsExpediente, intResultado As Integer
        Set objExpediente = New clsExpediente
        intResultado = objExpediente.ActualizaResponsable(Val(lblCodigoExpediente.Caption), Val(cboResponsableExpediente.Codigo))
        Set objExpediente = Nothing
        
    Else
        
        cboResponsableExpediente.Retroceder
        
    End If
End Sub

Private Sub cboTipoExpediente_Click()
    If bolTermino = False Then Exit Sub
    DatosAver cboTipoExpediente.Dato1
    
End Sub

Private Sub cmdCabecera_Click()
    
    If Val(lblCodigoExpediente.Caption) = 0 Then Exit Sub
    If cboTipoExpediente.Dato1 = "1" Then
        FrmExpediente.MoverCursor Val(lblCodigoExpediente.Caption)
        FrmExpediente.Show vbModal
    Else
        cmdCabecera.Enabled = False
    End If
    
End Sub

Private Sub CmdCancela_Click()
    objFunciones.ActualizaObjeto Me, False, False, "Daton"
    Accion = Nada
    Botones False
End Sub


Private Sub cmdCancelaEnvio_Click()
    Dim objMovimiento As clsMovimiento
    Set objMovimiento = New clsMovimiento
    objMovimiento.AnulaEnviaDocumento Val(TxtCodigo.Text)
    Set objMovimiento = Nothing
    
    lblArea.Caption = ""
    lblArea.Tag = ""
    lblResponsable.Caption = ""
    lblResponsable.Tag = ""
    lblEstado.Caption = ""
    lblEstado.Tag = ""
End Sub

Private Sub CmdEdita_Click()
    If Val(Trim(TxtCodigo.Text)) = 0 Then Exit Sub
    objFunciones.ActualizaObjeto Me, False, True
    TxtExpediente.Locked = True
    Botones (True)
    Accion = Edicion
End Sub

Private Sub CmdElimina_Click()
    If Val(TxtCodigo.Text) = 0 Then Exit Sub
    Dim objDocumento As clsDocumento, intResultado As Integer
    Set objDocumento = New clsDocumento
    intResultado = objDocumento.Elimina(Val(TxtCodigo.Text))
    If intResultado > 0 Then
        MnuMensaje.Caption = "El Registro fue eliminado con exito": PopupMenu Mensaje, , Me.Width, 0
        'objFunciones.ActualizaObjeto Me, True, False, "Daton"
        'Botones (False)
        Accion = Eliminacion
        Set objDocumento = Nothing
        Unload Me
        Set FrmDocumento = Nothing
    End If
    Set objDocumento = Nothing
    
    
End Sub

Private Sub cmdEnvia_Click()
    
    If Val(TxtCodigo.Text) = 0 Then
        
        MnuMensaje.Caption = "Por Favor primero Ingrese el Escrito": PopupMenu Mensaje, , Me.Width, 0
        Exit Sub
        
    End If
    
    Dim di As CFormsDataAccess
    Set di = New CFormsDataAccess
    Set EventsHandler = New CEventsHandler
    di.Constructor EventsHandler
    di.OpenForm "frmEnvio"
    Set di = Nothing
    Set EventsHandler = Nothing
    
    
    
End Sub



Private Sub CmdGraba_Click()
    Dim strFecha As String
    
    'strFecha = txtFechaIngreso.Value
    
    
    If Val(cboTipoExpediente.Codigo) = 0 Then
        MsgBox ("Por favor ingrese tipo de expediente")
        Exit Sub
    End If
    
    If TxtExpediente.Visible = False And Val(cboProcedencia.Codigo) = 0 Then
        MsgBox ("Por favor ingrese Procedencia del Documento")
        Exit Sub
    End If
    
    Dim objDocumento As clsDocumento, intCodigoEscrito As Integer, intCodigoExpediente As Integer
    Set objDocumento = New clsDocumento
    
    intCodigoExpediente = objDocumento.InsertaExpediente(TxtExpediente.Visible, _
    Trim$(txtFechaIngreso.Value), _
    Val(cboTipoExpediente.Codigo), _
    Val(lblArea.Tag), _
    Val(TxtExpediente.Text), _
    Year(Trim(TxtAño.Value)), _
    Val(cboProcedencia.Codigo), _
    Val(cboMateria.Codigo), _
    Val(cboSubMateria.Codigo), _
    Val(cboRegion.Codigo), _
    Val(cboProvincia.Codigo), _
    Val(cboDistrito.Codigo))
    
    lblCodigoExpediente.Caption = intCodigoExpediente 'Codigo de Expediente
    
    intCodigoEscrito = objDocumento.InsertaEscrito(TxtExpediente.Visible, CByte(Accion), _
    Trim$(txtFechaIngreso.Value), IIf(chkFax.Value = 1, "1", "0"), _
    intCodigoExpediente, Val(TxtEscritoNumero.Text), _
    Trim$(TxtEscritoLetra.Text), Trim$(TxtDireccion.Text), _
    Val(cboDocumento.Codigo), Trim$(TxtNumero.Text), _
    Trim$(TxtRecurrente.Text), Trim$(TxtLE.Text), _
    Trim$(txtTelefono.Text), Trim$(txtEmail.Text), _
    Trim$(TxtAsunto.Text), Val(TxtFolios.Text), _
    Trim$(TxtCargo.Text), Val(lblEstado.Tag), _
    Val(TxtCodigo.Text))
    
    TxtCodigo.Text = intCodigoEscrito 'Codigo de Escrito
    
    If intCodigoEscrito > 0 Then
        
        MnuMensaje.Caption = "El Registro fue guardado con exito": PopupMenu Mensaje, , Me.Width, 0
        objFunciones.ActualizaObjeto Me, False, False, "Daton"
        Accion = Nada
        Botones (False)
        
    End If
    
End Sub

Private Sub CmdGrabaObservacion_Click()
    
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    strSql = objFunciones.Parametros("UPDATE Documento SET observacion = '?', nota = '?' " & _
    "WHERE codigo = ? ", _
    objFunciones.ReemplazarCaracter(TxtObservacion.Text), _
    objFunciones.ReemplazarCaracter(txtNota.Text), _
    Val(Trim$(TxtCodigo.Text)))
    objConexion.Actualizacion (strSql)
    Set objConexion = Nothing
    MnuMensaje.Caption = "La Información fue guardado con exito": PopupMenu Mensaje, , Me.Width, 0
    
End Sub



Private Sub CmdNuevo_Click()
    
    Accion = Grabacion
    objFunciones.ActualizaObjeto Me, True, True, "Daton"
    Botones True
    
    'Poner Ubicacion por defecto
    cboRegion.Codigo = 14
    cboProvincia.Codigo = 1
    cboDistrito.Codigo = 1
    txtFechaIngreso.Value = Now
    
    'Tipo de Expediente por defecto
    cboTipoExpediente.Codigo = TDefecto.CodigoTipoExpediente
    
    ' PConsulta 0, SQLParams("SELECT expediente FROM TipoExpediente WHERE codigo = '?'", Glo.IDTIPOEXPEDIENTE)
    ' If RsC.RecordCount <> 0 Then
    '    If RsC!Expediente = 0 Then
    '       TxtExpediente.Visible = False
    '       TxtAño.Visible = False
    '       LblExpediente.Visible = False
    '       LblEscrito.Visible = False
    '       TxtEscritoNumero.Visible = False
    '       TxtEscritoLetra.Visible = False
    '      ElseIf RsC!Expediente = 1 Then
    '       TxtExpediente.Visible = True
    '       TxtAño.Visible = True
    '       LblExpediente.Visible = True
    '       TxtEscritoNumero.Visible = True
    '       TxtEscritoLetra.Visible = True
    '    End If
    ' End If
    
    TxtAño.Value = Date
    
    
    If TxtExpediente.Visible = True Then TxtExpediente.SetFocus
    
End Sub

Private Sub cmdReporte_Click()
    If Val(TxtCodigo.Text) = 0 And Val(lblCodigoExpediente.Caption) = 0 Then Exit Sub
    Dim objRpt2 As clsReporte
    Set objRpt2 = New clsReporte
    objRpt2.Expediente " And Expediente.codigo = " & Val(lblCodigoExpediente.Caption), " And Documento.codigo = " & Val(TxtCodigo.Text)
    Set objRpt2 = Nothing
End Sub

Private Sub CmdSalir_Click()
    
    Unload Me
    
End Sub

Private Sub CmdCargo_Click()
    Unload Me
    Set FrmDocumento = Nothing
    FrmReciente.Show vbModal
End Sub



Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    bolTermino = False
    txtFechaIngreso.Value = Now
    TxtAño.Value = Date
    
    Set objFunciones = New ClsFunciones
    objFunciones.ActualizaObjeto Me, True, False, "Daton"
    objFunciones.QuitarMenuFormulario Me.hwnd
    
    cboTipoExpediente.EjecutaConsulta (comboExpediente)
    cboMateria.EjecutaConsulta (comboMateria)
    cboMateria.Ancho 300
    cboRegion.EjecutaConsulta (comboRegion)
    
    cboDocumento.EjecutaConsulta (comboDocumento)
    cboDocumento.Ancho 250
    cboProcedencia.EjecutaConsulta (comboProcedencia)
    cboProcedencia.Ancho 350
    
    cboEstadoEscrito.EjecutaConsulta (comboEstado)
    cboEstadoEscrito.BackColor = &H400040
    cboEstadoEscrito.HabilitarManualmente = True
    cboEstadoEscrito.Habilitar = False
    
    cboEstadoExpediente.EjecutaConsulta (comboEstado)
    cboEstadoExpediente.BackColor = &H400000
    cboEstadoExpediente.HabilitarManualmente = True
    cboEstadoExpediente.Habilitar = False
    
    cboResponsableExpediente.EjecutaConsulta (comboUsuarioResponsable)
    cboResponsableExpediente.BackColor = &H400000
    cboResponsableExpediente.HabilitarManualmente = True
    cboResponsableExpediente.Habilitar = False
    
    bolTermino = True
    
    Call Botones(False)
    
    If Accion = Nada Then
        
        fraResponsable.Visible = False
        VerDetalles False
        
    ElseIf Accion = VerEscrito Then
        
        VerDetalles TPrivilegio.VerDetalles
        CmdNuevo.Visible = False
        
    End If
    
End Sub

Private Sub Botones(Estado As Boolean)
    CmdNuevo.Enabled = Not Estado
    CmdCargo.Enabled = Not Estado
    cmdReporte.Enabled = Not Estado
    If Accion = Grabacion Then
        trvResultado.Visible = True
    Else
        trvResultado.Visible = False
    End If
    cmdCancela.Enabled = Estado
    cmdGraba.Enabled = Estado
    cmdElimina.Enabled = Not Estado
    cmdEdita.Enabled = Not Estado
End Sub

Public Sub MoverCursor(intCodigo As Integer)
    
    Dim objDocumento As clsDocumento, Rs As ADODB.Recordset
    Set objDocumento = New clsDocumento
    Set Rs = New ADODB.Recordset
    
    Set Rs = objDocumento.Edita(intCodigo)
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    TxtCodigo.Text = "" & Rs!Codigo
    lblCodigoExpediente.Caption = "" & Rs!IDEXPEDIENTE
    If Rs!fax = True Then
        chkFax.Value = 1
    End If
    
    If Not IsNull(Rs!AÑO) Then TxtAño.Value = "01/01/" & Rs!AÑO
    cboProcedencia.Codigo = 0 & Rs!IDPROCEDENCIA
    bolTermino = True
    cboTipoExpediente.Codigo = 0 & Rs!IDTIPOEXPEDIENTE
    
    TxtExpediente.Text = "" & Rs!Expediente
    TxtEscritoNumero.Text = "" & Rs!ESCRITONUMERO
    TxtEscritoLetra.Text = "" & Trim("" & Rs!ESCRITOLETRA)
    cboDocumento.Codigo = 0 & Rs!IDtipo
    cboMateria.Codigo = 0 & Rs!IDMateria
    TxtNumero.Text = "" & Rs!Numero
    
    Dim strUbigeo As String
    strUbigeo = Trim$("" & Rs!Ubigeo)
    
    If Len(strUbigeo) = 6 Then
        cboRegion.Codigo = 0 & Val(Mid(strUbigeo, 1, 2))
        cboProvincia.Codigo = Val(Mid(strUbigeo, 3, 2))
        cboDistrito.Codigo = Val(Mid(strUbigeo, 5, 2))
    Else
        cboRegion.Codigo = 0
        cboProvincia.Codigo = 0
        cboDistrito.Codigo = 0
    End If
    bolTermino = False
    
    TxtDireccion.Text = "" & Rs!Direccion
    TxtRecurrente.Text = "" & Rs!Recurrente
    TxtAsunto.Text = "" & Rs!Asunto
    TxtObservacion = "" & Rs!OBSERVACIONescrito
    txtNota.Text = "" & Rs!nota
    TxtFolios.Text = "" & Rs!FOLIOS
    
    TxtCargo.Text = "" & Rs!Cargo
    TxtLE.Text = "" & Rs!LE
    
    LblResponsableEscrito.Caption = "" & Rs!ResponsableEscrito
    LblFechaRecepcionEscrito.Caption = "" & Format(Rs!fecharecepcionescrito, "dd mmmm yyyy ttttt")
    If Not IsNull(Rs!fechaingresoescrito) Then
        txtFechaIngreso.Value = Format(Rs!fechaingresoescrito, "dd mmmm yyyy ttttt")
    End If
    cboEstadoEscrito.Codigo = 0 & Rs!idestadoescrito
    
    'Responsable del Expediente
    If Rs!idestadoexpediente >= 0 Then
        cboEstadoExpediente.Codigo = 0 & Rs!idestadoexpediente
    End If
    If Rs!idresponsableexpediente >= 0 Then
        cboResponsableExpediente.Codigo = 0 & Rs!idresponsableexpediente
    End If
    'Fin de Responsable del Expediente
    
    If TUsuario.Codigo <> Rs!IDTiene Then
        fraEnvio.Visible = False
    End If
    
    Dim objConexion As ClsConexion, RsTemp As ADODB.Recordset, strSql As String
    Set objConexion = New ClsConexion
    
    strSql = "UPDATE Documento SET idarea = ?, idrecepcion = ?, fechaenvio = ?, " & _
    "idestadotemp = ?, nota = ? WHERE codigo = ? "
    
    If Not IsNull(Rs!fechaenvio) Then
        
        strSql = "SELECT Documento.idrecepcion AS idrecepcion,  " & _
        "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS responsable, " & _
        "Documento.idestadotemp AS idestadotemp, Estado.nombre As Estado, " & _
        "TipoArea.nombre As Area, Documento.idarea AS idarea, " & _
        "Documento.nota AS nota " & _
        "FROM Documento " & _
        "LEFT JOIN Personal ON Documento.idrecepcion = Personal.codigo " & _
        "LEFT JOIN TipoArea ON Documento.idarea = TipoArea.codigo " & _
        "LEFT JOIN Estado ON Documento.idestadotemp = Estado.codigo " & _
        "WHERE Documento.codigo = '?' "
        
        Set RsTemp = objConexion.Consulta(objFunciones.Parametros(strSql, 0 & Rs!Codigo))
        
        If RsTemp.RecordCount <> 0 Then
            
            lblArea.Caption = "" & RsTemp!Area
            lblArea.Tag = "" & RsTemp!IDarea
            lblEstado.Caption = "" & RsTemp!Estado
            lblEstado.Tag = "" & RsTemp!IDestadotemp
            lblResponsable.Caption = "" & RsTemp!Responsable
            lblResponsable.Tag = "" & RsTemp!idrecepcion
            txtNota.Text = "" & RsTemp!nota
            
        End If
        
    End If
    
    objDocumento.HistoriaEscrito DataGrid1, Rs!Codigo
    'CmdNuevo.Visible = False
    
    'SI EL ESCRITO NO ESTA EN SUS MANOS PONERLO INVISIBLE
    '  If Rs!idtiene <> TUsuario.Codigo Then
    '     FraEnvio.Visible = False
    '     If Glo.ADMINSITRADOR <> 1 Then
    '        CmdEdita.Visible = False
    '     End If
    '  End If
    
End Sub





'

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If (Accion = Grabacion Or Accion = Edicion) And TxtAsunto.Locked = False Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    
End Sub

Private Sub lblMenu_Click()
    If Accion = Grabacion Then
        Dim objExpediente As clsExpediente, intSiguiente As Integer
        Set objExpediente = New clsExpediente
        intSiguiente = objExpediente.SiguienteExpediente(Val(cboTipoExpediente.Codigo), Year(TxtAño.Value))
        MsgBox ("El siguiente EXPEDIENTE " & cboTipoExpediente.Nombre & " es el número " & intSiguiente + 1)
    Else
        MsgBox ("Por favor precione el Boton NUEVO documento ")
    End If
End Sub

Private Sub trvResultado_DblClick()
    
    If trvResultado.Nodes.Count = 0 Then Exit Sub
    Dim strCriterioExpediente As String, strCriterioEscrito As String
    
    If Left(Trim(trvResultado.SelectedItem.Tag), 1) = "1" Then
        strCriterioExpediente = " And Expediente.codigo = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
        strCriterioEscrito = " And Documento.idexpediente = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
    ElseIf Left(Trim(trvResultado.SelectedItem.Tag), 1) = "2" Then
        strCriterioExpediente = " And Expediente.codigo = " & Val(Mid(Trim(trvResultado.SelectedItem.Parent.Tag), 3, 6))
        strCriterioEscrito = " And Documento.codigo = " & Val(Mid(Trim(trvResultado.SelectedItem.Tag), 3, 6))
    End If
    
    Dim objRpt As clsReporte
    Set objRpt = New clsReporte
    objRpt.Expediente strCriterioExpediente, strCriterioEscrito
    Set objRpt = Nothing
    
End Sub

Private Sub TxtAño_Change()
    BuscaExpediente Val(cboTipoExpediente.Codigo), Val(Trim(TxtExpediente.Text)), Format(TxtAño.Value, "yyyy")
End Sub


Private Sub TxtAsunto_LostFocus()
    TxtAsunto.Text = UCase(TxtAsunto.Text)
End Sub

Private Sub TxtCargo_LostFocus()
    TxtCargo.Text = UCase(TxtCargo.Text)
End Sub

Private Sub TxtDireccion_LostFocus()
    TxtDireccion.Text = UCase(TxtDireccion.Text)
End Sub

Private Sub TxtEscritoLetra_LostFocus()
    TxtEscritoLetra.Text = UCase(TxtEscritoLetra.Text)
End Sub

Private Sub TxtEscritoNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii, 1, 255)
End Sub

Private Sub TxtExpediente_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        BuscaExpediente Val(cboTipoExpediente.Codigo), Val(TxtExpediente.Text), Format(TxtAño.Value, "yyyy")
    End If
End Sub

Private Sub TxtExpediente_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii, 1, 10000)
End Sub

Private Sub TxtFolios_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub


Private Sub TxtLE_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        Dim objPadron As clsPadron
        Set objPadron = New clsPadron
        If Len(Trim(TxtLE.Text)) < 8 Then
            MsgBox ("Por favor ingrese Correctamente el D.N.I.")
            Exit Sub
        End If
        objPadron.Consulta False, Trim$(TxtLE.Text)
        If objPadron.Ubicado = True Then
            TxtRecurrente.Text = "" & objPadron.Nombre & " " & objPadron.ApellidoPaterno & " " & objPadron.ApellidoMaterno
        Else
            MnuMensaje.Caption = "Persona no encontrada en el Padron": PopupMenu Mensaje, , Me.Width, 0
        End If
    End If
End Sub

Private Sub TxtLE_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtNota_LostFocus()
    txtNota.Text = UCase(txtNota.Text)
    If Val(Trim(TxtCodigo.Text)) = 0 Then Exit Sub
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    strSql = objFunciones.Parametros("UPDATE Documento SET nota = '?' WHERE codigo = ? ", _
    objFunciones.ReemplazarCaracter(txtNota.Text), Val(Trim$(TxtCodigo.Text)))
    Set objConexion = Nothing
    
End Sub

Private Sub TxtNumero_LostFocus()
    TxtNumero.Text = UCase(TxtNumero.Text)
End Sub


Private Sub TxtObservacion_LostFocus()
    TxtObservacion.Text = UCase(TxtObservacion.Text)
    If Val(Trim(TxtCodigo.Text)) = 0 Then Exit Sub
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    strSql = objFunciones.Parametros("UPDATE Documento SET observacion = '?' WHERE codigo = ? ", _
    objFunciones.ReemplazarCaracter(TxtObservacion.Text), Val(Trim$(TxtCodigo.Text)))
    Set objConexion = Nothing
End Sub


Private Sub BuscaExpediente(intIDTipo As Integer, intExpediente As Integer, strAno As String)
    
    Dim objDocumento As clsDocumento, Rs As ADODB.Recordset, I As Integer
    Set objDocumento = New clsDocumento
    Set Rs = objDocumento.Escritos(intIDTipo, intExpediente, strAno)
    
    If Rs.RecordCount <> 0 Then
        
        lblCodigoExpediente.Caption = "" & Rs!Codigo
        
        Dim strUbigeo As String
        strUbigeo = Trim$("" & Rs!Ubigeo)
        
        If Len(strUbigeo) = 6 Then
            cboRegion.Codigo = 0 & Val(Mid(strUbigeo, 1, 2))
            cboProvincia.Codigo = 0 & Val(Mid(strUbigeo, 3, 2))
            cboDistrito.Codigo = 0 & Val(Mid(strUbigeo, 5, 2))
        Else
            cboRegion.Codigo = 0
            cboProvincia.Codigo = 0
            cboDistrito.Codigo = 0
        End If
        
        cboMateria.Codigo = 0 & Rs!IDMateria
        cboProcedencia.Codigo = 0 & Rs!IDPROCEDENCIA
        LblN.Caption = "" & Rs.RecordCount
        
        Dim ND As Node, Nd2 As Node
        Dim strTexto As String
        trvResultado.ImageList = FrmDibujos.Image16
        trvResultado.Nodes.Clear
        SendMessage trvResultado.hwnd, WM_SETREDRAW, False, 0
        Dim sN As Double: sN = 0
        Dim strExpediente As String * 11
        Dim strEscrito As String * 7
        
        If Rs.RecordCount <> 0 Then
            
            Rs.MoveFirst
            strExpediente = Trim$("" & Rs!Expediente) & String(11 - Len(Trim$("" & Rs!Expediente)), " ")
            strTexto = strExpediente
            Set ND = trvResultado.Nodes.Add(, , , strTexto, "expedientevalido")
            strTexto = "1-" & String(6 - Len(Rs!Codigo), "0") & Rs!Codigo
            ND.Tag = strTexto
            For I = 0 To Rs.RecordCount - 1
                strEscrito = Trim$("" & Rs!Escrito) & String(7 - Len(Trim$("" & Rs!Escrito)), " ")
                strTexto = strEscrito & Rs!Recurrente & " - " & Rs!Cargo
                Set Nd2 = trvResultado.Nodes.Add(ND.Index, tvwChild, , strTexto, "escritovalido")
                strTexto = "2-" & String(6 - Len(Rs!idescrito), "0") & Rs!idescrito
                Nd2.Tag = strTexto
                Rs.MoveNext
            Next I
            ND.Expanded = True
            
            'trvResultado.Nodes(i).Expanded = True
            
        End If
        
        SendMessage trvResultado.hwnd, WM_SETREDRAW, True, 0
        ' trvResultado.Nodes.Item.Expanded = True
        Set Rs = Nothing
        Set objDocumento = Nothing
        
    Else
        lblCodigoExpediente.Caption = ""
        cboRegion.Codigo = 0
        cboProvincia.Codigo = 0
        cboDistrito.Codigo = 0
        cboMateria.Codigo = 0
        cboProcedencia.Codigo = 0
        LblN.Caption = 0
        trvResultado.Nodes.Clear
    End If
    
    
End Sub

Private Sub TxtRecurrente_LostFocus()
    TxtRecurrente.Text = UCase(TxtRecurrente.Text)
End Sub

Private Sub txtTelefono_LostFocus()
    txtTelefono.Text = UCase(txtTelefono.Text)
End Sub


Public Sub VerDetalles(Optional bolVer As Boolean = False)
    
    lblTituloObservacion.Visible = bolVer
    TxtObservacion.Visible = bolVer
    cmdGrabaObservacion.Visible = bolVer
    txtNota.Visible = bolVer
    fraResponsable.Visible = bolVer
    DataGrid1.Visible = bolVer
    
End Sub
Private Sub DatosAver(strBoolean As String)
    If Trim(strBoolean) = "" Then Exit Sub
    
    lblMenu.Visible = CBool(strBoolean)
    LblExpediente.Visible = CBool(strBoolean)
    LblEscrito.Visible = CBool(strBoolean)
    TxtExpediente.Visible = CBool(strBoolean)
    TxtAño.Visible = CBool(strBoolean)
    TxtEscritoNumero.Visible = CBool(strBoolean)
    TxtEscritoLetra.Visible = CBool(strBoolean)
    
    cboProcedencia.Visible = Not CBool(strBoolean)
    lblProcedencia.Visible = Not CBool(strBoolean)
    
    lblMateria.Visible = CBool(strBoolean)
    lblSubMateria.Visible = CBool(strBoolean)
    cboMateria.Visible = CBool(strBoolean)
    cboSubMateria.Visible = CBool(strBoolean)
    
End Sub
