VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmExpediente 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   ClientHeight    =   8880
   ClientLeft      =   3585
   ClientTop       =   3975
   ClientWidth     =   11790
   ControlBox      =   0   'False
   FillColor       =   &H0080FF80&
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
   ForeColor       =   &H00000000&
   Icon            =   "FrmAdjunto.frx":0000
   LinkTopic       =   "Form1"
   PaletteMode     =   2  'Custom
   ScaleHeight     =   8880
   ScaleWidth      =   11790
   StartUpPosition =   1  'CenterOwner
   Begin TabDlg.SSTab SSTab1 
      Height          =   6675
      Left            =   75
      TabIndex        =   33
      Top             =   1050
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   11774
      _Version        =   393216
      TabHeight       =   476
      BackColor       =   0
      TabCaption(0)   =   "RES/ACUERDO/OFICIO/INF"
      TabPicture(0)   =   "FrmAdjunto.frx":000C
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "LblObservacion"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Recurrenter"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cboTipoDocumentoGenerado"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cGenerado"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "TxtAcuerdo"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "TxtObservacion"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "TxtInforme"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "cmdMas"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).ControlCount=   9
      TabCaption(1)   =   "ESCRITOS"
      TabPicture(1)   =   "FrmAdjunto.frx":0028
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cEscrito"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "GENERADOS"
      TabPicture(2)   =   "FrmAdjunto.frx":0044
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "VScroll1"
      Tab(2).ControlCount=   1
      Begin VB.CommandButton cmdMas 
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
         Height          =   600
         Left            =   10890
         Picture         =   "FrmAdjunto.frx":0060
         Style           =   1  'Graphical
         TabIndex        =   42
         Tag             =   "Edita"
         ToolTipText     =   "Editar"
         Top             =   2250
         Width           =   600
      End
      Begin VB.VScrollBar VScroll1 
         Height          =   4635
         Left            =   -63825
         TabIndex        =   39
         Top             =   825
         Width           =   285
      End
      Begin VB.TextBox TxtInforme 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   7470
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   36
         Tag             =   "No"
         Top             =   1800
         Width           =   4035
      End
      Begin VB.TextBox TxtObservacion 
         BackColor       =   &H00000040&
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
         Height          =   1110
         Left            =   6390
         MaxLength       =   400
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   35
         Tag             =   "No"
         Top             =   630
         Width           =   5175
      End
      Begin VB.TextBox TxtAcuerdo 
         BackColor       =   &H00000040&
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
         Height          =   2505
         Left            =   75
         MaxLength       =   1900
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   34
         Tag             =   "No"
         Top             =   360
         Width           =   6285
      End
      Begin Documento.cEscrito cEscrito 
         Height          =   6240
         Left            =   -74910
         TabIndex        =   40
         Top             =   360
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   11007
      End
      Begin Documento.cGenerado cGenerado 
         Height          =   3540
         Left            =   75
         TabIndex        =   41
         Top             =   3000
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   6244
      End
      Begin Documento.cCbo cboTipoDocumentoGenerado 
         Height          =   390
         Left            =   7470
         TabIndex        =   43
         Tag             =   "No"
         Top             =   2430
         Width           =   3300
         _ExtentX        =   5821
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "GENERAR"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6390
         TabIndex        =   44
         Top             =   2475
         Width           =   885
      End
      Begin VB.Label Recurrenter 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "INFORME"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6390
         TabIndex        =   38
         Tag             =   "No"
         Top             =   1800
         Width           =   990
         WordWrap        =   -1  'True
      End
      Begin VB.Label LblObservacion 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OBSERVACIÓN/REFERENCIA"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   6390
         TabIndex        =   37
         Tag             =   "No"
         Top             =   360
         Width           =   2700
      End
   End
   Begin VB.Frame fraResponsable 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   1110
      Left            =   75
      TabIndex        =   19
      Top             =   7425
      Width           =   5205
      Begin Documento.cCbo cboEstado 
         Height          =   390
         Left            =   3225
         TabIndex        =   26
         Top             =   675
         Width           =   1965
         _ExtentX        =   3466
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
      Begin Documento.cCbo cboResponsable 
         Height          =   390
         Left            =   75
         TabIndex        =   27
         Top             =   675
         Width           =   3090
         _ExtentX        =   5450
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
      Begin VB.Label lblEtiquetaResponsable 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Responsable"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   30
         Top             =   450
         Width           =   930
      End
      Begin VB.Label LblResponsableIngreso 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "-"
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
         Left            =   1725
         TabIndex        =   29
         Tag             =   "Dato"
         Top             =   225
         Width           =   75
      End
      Begin VB.Label LblFechaIngresoo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "-"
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
         Left            =   1725
         TabIndex        =   28
         Tag             =   "Dato"
         Top             =   0
         Width           =   75
      End
      Begin VB.Label lblEtiquetaResponsableIngreso 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsable Ingreso:"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   25
         Tag             =   "No"
         Top             =   225
         Width           =   1560
      End
      Begin VB.Label Label2 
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
         TabIndex        =   24
         Top             =   2550
         Visible         =   0   'False
         Width           =   1965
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
         TabIndex        =   23
         Top             =   2700
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha ingreso:"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   22
         Tag             =   "No"
         Top             =   0
         Width           =   1065
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Estado"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3225
         TabIndex        =   21
         Tag             =   "No"
         Top             =   450
         Width           =   480
      End
      Begin VB.Label lblEtiquetaExpediente 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Height          =   210
         Left            =   495
         TabIndex        =   20
         Tag             =   "No"
         Top             =   300
         Width           =   60
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000005&
         X1              =   -150
         X2              =   0
         Y1              =   300
         Y2              =   300
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H00400000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FFFFFF&
         Height          =   2115
         Left            =   -225
         Top             =   300
         Width           =   7725
      End
   End
   Begin VB.Frame fraEditaExpediente 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   10575
      TabIndex        =   15
      Top             =   0
      Width           =   1500
      Begin VB.CommandButton cmdEditaExpediente 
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
         Left            =   825
         Picture         =   "FrmAdjunto.frx":0D2A
         Style           =   1  'Graphical
         TabIndex        =   18
         ToolTipText     =   "Editar Expediente"
         Top             =   75
         Width           =   500
      End
      Begin VB.CommandButton cmdGrabaExpediente 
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
         Left            =   600
         Picture         =   "FrmAdjunto.frx":19F4
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Grabar"
         Top             =   75
         Visible         =   0   'False
         Width           =   500
      End
      Begin VB.CommandButton cmdCancela 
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
         Left            =   75
         Picture         =   "FrmAdjunto.frx":26BE
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Cancelar"
         Top             =   75
         Visible         =   0   'False
         Width           =   500
      End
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
      Left            =   9225
      Picture         =   "FrmAdjunto.frx":3388
      Style           =   1  'Graphical
      TabIndex        =   12
      Tag             =   "Graba"
      ToolTipText     =   "Grabar"
      Top             =   7800
      Width           =   800
   End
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
      Left            =   10875
      Picture         =   "FrmAdjunto.frx":5052
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salir"
      Top             =   7800
      Width           =   800
   End
   Begin VB.CommandButton CmdImprime 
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
      Height          =   1000
      Left            =   10050
      Picture         =   "FrmAdjunto.frx":6D1C
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   7800
      Width           =   800
   End
   Begin Documento.cCbo cboMateria 
      Height          =   390
      Left            =   75
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   600
      Width           =   2550
      _ExtentX        =   4498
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
   Begin Documento.cCbo cboRegion 
      Height          =   390
      Left            =   5025
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   600
      Width           =   1740
      _ExtentX        =   3069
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
   Begin Documento.cCbo cboProvincia 
      Height          =   390
      Left            =   6825
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   600
      Width           =   2190
      _ExtentX        =   3863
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
   Begin Documento.cCbo cboDistrito 
      Height          =   390
      Left            =   9075
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   600
      Width           =   2565
      _ExtentX        =   4524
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
   Begin Documento.cCbo cboProcedencia 
      Height          =   390
      Left            =   75
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   600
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
   Begin Documento.cCbo cboSubMateria 
      Height          =   390
      Left            =   2700
      TabIndex        =   31
      Tag             =   "Dato"
      Top             =   600
      Width           =   2250
      _ExtentX        =   3969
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
   Begin VB.Label lblSubMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&SUB MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2625
      TabIndex        =   32
      Top             =   375
      Width           =   1350
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DISTRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   9075
      TabIndex        =   8
      Tag             =   "No"
      Top             =   375
      Width           =   960
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00404040&
      FillColor       =   &H00404040&
      Height          =   540
      Left            =   10575
      Top             =   -75
      Width           =   1230
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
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
      Left            =   2100
      TabIndex        =   13
      Top             =   8625
      Visible         =   0   'False
      Width           =   120
   End
   Begin VB.Label lblProcedencia 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PROCEDENCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   45
      TabIndex        =   10
      Tag             =   "No"
      Top             =   375
      Width           =   1380
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "REGIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5025
      TabIndex        =   9
      Tag             =   "No"
      Top             =   375
      Width           =   735
   End
   Begin VB.Label lblMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   7
      Top             =   375
      Width           =   885
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PROVINCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   6825
      TabIndex        =   6
      Tag             =   "No"
      Top             =   375
      Width           =   1080
   End
   Begin VB.Label lblExpediente 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FF0000&
      Caption         =   "J-0999-2005"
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
      Height          =   330
      Left            =   75
      TabIndex        =   14
      Top             =   15
      Width           =   10440
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      FillColor       =   &H00404040&
      Height          =   655
      Left            =   -300
      Top             =   365
      Width           =   12495
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00FF0000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   450
      Left            =   0
      Top             =   0
      Width           =   10570
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmExpediente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim iFullFormHeigth As Long
Dim iFullFormWidth As Long
Dim oldvPos As Long
Dim oldhPos As Long

Dim objFunciones As ClsFunciones

Private bolTermino As Boolean

Dim Col, Obj, I As Integer

Dim lngAncho As Long

Private Sub cboEstado_Click()
    
    If bolTermino = False Then Exit Sub
    
    If MsgBox("¿Desea actualizar el NUEVO Estado del Expediente?", vbYesNo) = vbYes Then
        Dim objExpediente As clsExpediente, intResultado As Integer
        Set objExpediente = New clsExpediente
        intResultado = objExpediente.ActualizaEstado(Val(lblCodigo.Caption), Val(cboEstado.Codigo))
        Set objExpediente = Nothing
    Else
        cboEstado.Retroceder
    End If
    
End Sub

Private Sub cboMateria_Click()
    If bolTermino = False Then Exit Sub
    cboSubMateria.ID1 = cboMateria.Codigo
    cboSubMateria.EjecutaConsulta (comboSubMateria)
End Sub

Private Sub cboProvincia_Click()
    
    cboDistrito.ID1 = cboRegion.Codigo
    cboDistrito.ID2 = cboProvincia.Codigo
    cboDistrito.EjecutaConsulta (comboDistrito)
    
End Sub

Private Sub cboRegion_Click()
    cboProvincia.ID1 = cboRegion.Codigo
    cboProvincia.EjecutaConsulta (comboProvincia)
End Sub

Private Sub cboResponsable_Click()
    
    If bolTermino = False Then Exit Sub
    
    If MsgBox("¿Desea actualizar el NUEVO Responsable del Expediente?", vbYesNo) = vbYes Then
        
        Dim objExpediente As clsExpediente, intResultado As Integer
        Set objExpediente = New clsExpediente
        intResultado = objExpediente.ActualizaResponsable(Val(lblCodigo.Caption), Val(cboResponsable.Codigo))
        Set objExpediente = Nothing
        
    Else
        
        cboResponsable.Retroceder
        
    End If
    
End Sub



'    FrmDocumento.Accion = Nada
'    FrmDocumento.MoverCursor cEscrito(i).Codigo
'    FrmDocumento.cmdCabecera.Visible = False
'    FrmDocumento.Show vbModal

'  If Glo.VERTODO = 1 Then
'    frmDocumento.FraResponsable.Visible = True
'    frmDocumento.DataGrid1.Visible = True
'    frmDocumento.FraObservacion.Visible = True
'  End If
'
'  frmDocumento.CmdNuevo.Visible = False
'
'  If LblEscrito(Index).BackColor = &H808080 Then
'     TEvento.GRABA = 0
'  End If







Private Sub CmdCancela_Click()
    objFunciones.ActualizaObjeto Me, False, False
    CmdCancela.Visible = False
    cmdGrabaExpediente.Visible = False
    cmdEditaExpediente.Visible = True
End Sub



Private Sub cmdEditaExpediente_Click()
    
    objFunciones.ActualizaObjeto Me, False, True
    CmdCancela.Visible = True
    cmdGrabaExpediente.Visible = True
    cmdEditaExpediente.Visible = False
    
End Sub

Private Sub CmdGraba_Click()
    
    '    Dim objExpediente As clsExpediente, intResultado As Integer
    '    Set objExpediente = New clsExpediente
    '
    '    intResultado = objExpediente.ActualizaObservacionExpediente(Val(Trim(lblCodigo.Caption)), _
    '    Trim$(TxtInforme.Text), Trim$(TxtAcuerdo.Text), _
    '    Trim$(TxtObservacion.Text))
    '
    '    For i = 1 To 7 'cEscrito.Codigo
    '        If cEscrito(i).Modificado = True Then
    '            intResultado = objExpediente.ActualizaObservacionEscritos( _
    '            cEscrito(i).Codigo, Trim$(cEscrito(i).Observacion))
    '        End If
    '    Next i
    '
    '    Set objExpediente = Nothing
    '    MnuMensaje.Caption = "La información se guardo con exito": PopupMenu Mensaje, , Me.Width, 0
    cGenerado.Graba
    objFunciones.Espera (1)
    cEscrito.Graba
    
End Sub

Private Sub cmdGrabaExpediente_Click()
    
    If Val(Trim(lblCodigo.Caption)) = 0 Then
        mnuMensaje.Caption = "Por Favor primero Ingrese el Expediente": PopupMenu Mensaje, , Me.Width, 0
        Exit Sub
    End If
    Dim objExpediente As clsExpediente, intResultado As Integer, strUbigeo As String, intIDAmbito As Integer
    Set objExpediente = New clsExpediente
    
    strUbigeo = (String(2 - Len(Trim$(Val(cboRegion.Codigo))), "0") & Val(cboRegion.Codigo) & _
    String$(2 - Len(Trim$(Val(cboProvincia.Codigo))), "0") & Val(cboProvincia.Codigo) & _
    String$(2 - Len(Trim$(Val(cboDistrito.Codigo))), "0") & Val(cboDistrito.Codigo))
    
    intResultado = objExpediente.Edita(Val(cboProcedencia.Codigo), _
    Val(cboMateria.Codigo), Val(cboSubMateria.Codigo), strUbigeo, _
    Val(Trim(lblCodigo.Caption)))
    
    CmdCancela.Visible = False
    cmdGrabaExpediente.Visible = False
    cmdEditaExpediente.Visible = True
    objFunciones.ActualizaObjeto Me, False, False
    
End Sub

Private Sub CmdImprime_Click()
    '    Dim objRpt1 As clsReporte
    '    Set objRpt1 = New clsReporte
    '    objRpt1.Expediente " And Expediente.codigo = " & (Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))), " And Documento.idexpediente = " & (Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6)))
    '    Set objRpt1 = Nothing
    
    Dim objReporte As clsReporte
    Set objReporte = New clsReporte
    objReporte.Expediente " And Expediente.codigo = " & Val(lblCodigo.Caption), " And Documento.idexpediente = " & Val(lblCodigo.Caption)
    Set objReporte = Nothing
    'Call BasConsulta.PReporteExpediente(, Val(Trim(Lblcodigo.Caption)))
End Sub

Private Sub cmdMas_Click()
    
    If cboTipoDocumentoGenerado.Codigo = 0 Then
        MsgBox ("Por favor ingrese tipo de Documento")
        Exit Sub
    End If
    Dim strTipo As String, intIDTipo As Integer, intIDExpediente As Integer
    
    strTipo = cboTipoDocumentoGenerado.Nombre
    intIDTipo = cboTipoDocumentoGenerado.Codigo
    intIDExpediente = Val(lblCodigo.Caption)
    
    cGenerado.ActualizaDocumento 1, intIDTipo, strTipo, Val(lblCodigo.Caption), _
    "", "", 0
    
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set FrmExpediente = Nothing
End Sub

Private Sub Form_Activate()
    
    bolTermino = True
    
End Sub

Private Sub Form_Load()
    
    bolTermino = False
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    objFunciones.ActualizaObjeto Me, False, False
    
    cboMateria.EjecutaConsulta (comboMateria)
    cboMateria.Ancho 300
    cboRegion.EjecutaConsulta (comboRegion)
    cboRegion.Ancho 170
    cboProvincia.ID1 = 0
    cboProvincia.EjecutaConsulta (comboProvincia)
    cboProvincia.Ancho 225
    cboDistrito.ID1 = 0
    cboDistrito.EjecutaConsulta (comboDistrito)
    cboDistrito.Ancho 200
    
    cboProcedencia.EjecutaConsulta (comboProcedencia)
    cboProcedencia.Ancho 350
    
    cboResponsable.EjecutaConsulta (comboUsuarioResponsable)
    cboResponsable.Ancho 350
    cboResponsable.BackColor = &H400000
    cboResponsable.HabilitarManualmente = True
    cboResponsable.Habilitar = False
    
    
    cboEstado.EjecutaConsulta (comboEstado)
    cboEstado.Ancho 200
    cboEstado.BackColor = &H400000
    cboEstado.HabilitarManualmente = True
    cboEstado.Habilitar = False
    
    cboTipoDocumentoGenerado.EjecutaConsulta (comboDocumentoGenerado)
    

    
    
    txtObservacion.Visible = TPrivilegio.VerDetalles
    LblObservacion.Visible = TPrivilegio.VerDetalles
    fraResponsable.Visible = TPrivilegio.VerDetalles
    
    bolTermino = True
    
    
End Sub

Private Sub Form_Resize()

    If txtObservacion.Visible = True Then txtObservacion.SetFocus
End Sub


Private Sub TxtAcuerdo_LostFocus()
    Dim objExpediente As clsExpediente, intResultado As Integer
    Set objExpediente = New clsExpediente
    
    intResultado = objExpediente.ActualizaObservacionExpediente(Val(Trim(lblCodigo.Caption)), _
    Trim$(TxtInforme.Text), Trim$(TxtAcuerdo.Text), _
    Trim$(txtObservacion.Text))
    Set objExpediente = Nothing
End Sub

Private Sub TxtInforme_LostFocus()
    Dim objExpediente As clsExpediente, intResultado As Integer
    Set objExpediente = New clsExpediente
    
    intResultado = objExpediente.ActualizaObservacionExpediente(Val(Trim(lblCodigo.Caption)), _
    Trim$(TxtInforme.Text), Trim$(TxtAcuerdo.Text), _
    Trim$(txtObservacion.Text))
    Set objExpediente = Nothing
End Sub



Private Sub TxtObservacion_LostFocus()
    Dim objExpediente As clsExpediente, intResultado As Integer
    Set objExpediente = New clsExpediente
    
    intResultado = objExpediente.ActualizaObservacionExpediente(Val(Trim(lblCodigo.Caption)), _
    Trim$(TxtInforme.Text), Trim$(TxtAcuerdo.Text), _
    Trim$(txtObservacion.Text))
    Set objExpediente = Nothing
End Sub
Public Sub MoverCursor(intCodigo As Integer)
    
    Dim objExpediente As clsExpediente, Rs As ADODB.Recordset
    Set objExpediente = New clsExpediente
    Set Rs = objExpediente.Muestra(intCodigo)
    
    If Rs.RecordCount <> 0 Then
        
        lblCodigo.Caption = "" & Rs!Codigo
        LblExpediente.Caption = "" & Rs!Expediente
        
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
        
        cboMateria.Visible = CBool(Rs!Dato1)
        lblMateria.Visible = CBool(Rs!Dato1)
        cboSubMateria.Visible = CBool(Rs!Dato1)
        lblSubMateria.Visible = CBool(Rs!Dato1)
        cboProcedencia.Visible = Not CBool(Rs!Dato1)
        lblProcedencia.Visible = Not CBool(Rs!Dato1)
        
        cboMateria.Codigo = 0 & Rs!IDMateria
        
        cboSubMateria.Codigo = 0 & Rs!IDsubMATERIA
        
        cboProcedencia.Codigo = 0 & Rs!IDPROCEDENCIA
        
        
        TxtInforme.Text = "" & Rs!INFORME
        TxtAcuerdo.Text = "" & Rs!ACUERDO
        txtObservacion.Text = "" & Rs!Observacion
        
        
        'Responsable del Expediente
        cboResponsable.Codigo = 0 & Rs!idresponsable
        cboEstado.Codigo = 0 + Rs!IDESTADO
        LblFechaIngresoo.Caption = "" & Format(Rs!FechaIngreso, "dddd dd mmmm yyyy ttttt")
        
        LblResponsableIngreso.Caption = "" & Rs!responsableingreso
    End If
    
    
    cEscrito.EjecutaConsulta intCodigo
    
    cGenerado.EjecutaConsulta intCodigo
    
    
    '    With sc_vertical
    '
    '        .Min = 0
    '        .Max = 32767 'lngAncho '32767
    '        .SmallChange = 1000
    '        .LargeChange = 3000
    '        .ZOrder 0
    '    End With

    Set objExpediente = Nothing
    Set Rs = Nothing
End Sub

'Private Sub pScrollForm()
'    'Dim ctl As Control
'    Dim i As Integer
'    'Moves each textbox and Control if the scrollbar is clicked
'    'For Each ctl In Me.Controls
'    'If Not (TypeOf ctl Is VScrollBar) And _
'    '  Not (TypeOf ctl Is PictureBox) And _
'    '  Not (TypeOf ctl Is HScrollBar) Then
'
''    For i = 0 To cEscrito.Count - 1
''
''        cEscrito(i).Top = cEscrito(i).Top + oldvPos - sc_vertical.Value
''
''    ' cEscrito(I).Left = cEscrito(I).Left + oldhPos - sc_vertical.Value
''    Next i
'
'    'Text1.Top = Text1.Top + oldvPos - sc_vertical.Value
'    'ctl.Top = ctl.Top + oldvPos - VScroll1.Value
'   ' Text1.Left = Text1.Left + oldhPos - sc_vertical.Value
'
'
'    ' ctl.Left = ctl.Left + oldhPos - HScroll1.Value
'    'End If
'    'Next
'
'    oldvPos = sc_vertical.Value
'    'oldhPos = VScroll1.Value
'End Sub


Public Sub VerDatalles(bolVer)
    
    
    
End Sub


