VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmExpediente 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SIPROCURA"
   ClientHeight    =   7950
   ClientLeft      =   2235
   ClientTop       =   2085
   ClientWidth     =   11790
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmClase.frx":0000
   KeyPreview      =   -1  'True
   ScaleHeight     =   7950
   ScaleWidth      =   11790
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fra 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4950
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11805
      Begin VB.TextBox TxtExpediente 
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
         Height          =   510
         Left            =   8640
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Tag             =   "Dato"
         Top             =   45
         Width           =   1620
      End
      Begin VB.TextBox TxtDemandante 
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
         Height          =   700
         Left            =   45
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Tag             =   "Dato"
         Top             =   1440
         Width           =   2900
      End
      Begin VB.TextBox TxtMonto 
         Alignment       =   1  'Right Justify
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
         Height          =   330
         Left            =   10260
         MaxLength       =   15
         TabIndex        =   13
         Tag             =   "Dato"
         Top             =   225
         Width           =   1470
      End
      Begin VB.TextBox TxtLegajo 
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
         Height          =   330
         Left            =   45
         MaxLength       =   4
         TabIndex        =   12
         Tag             =   "Dato"
         Top             =   225
         Width           =   560
      End
      Begin VB.TextBox txtDetalle 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1755
         Left            =   1770
         MaxLength       =   10000
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Tag             =   "Dato"
         Top             =   3150
         Width           =   9960
      End
      Begin VB.TextBox TxtDemandado 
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
         Height          =   700
         Left            =   2970
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   1440
         Width           =   2900
      End
      Begin VB.TextBox TxtParteCivil 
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
         Height          =   700
         Left            =   5895
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   1440
         Width           =   2900
      End
      Begin VB.TextBox TxtCodigo 
         BackColor       =   &H00FFC0FF&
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
         Height          =   270
         Left            =   135
         TabIndex        =   8
         Tag             =   "Dato"
         Top             =   3240
         Visible         =   0   'False
         Width           =   420
      End
      Begin SIPROCURA.cCbo cboExpediente 
         Height          =   330
         Left            =   1485
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   225
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   582
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComCtl2.DTPicker TxtAño 
         Height          =   330
         Left            =   630
         TabIndex        =   16
         Tag             =   "Dato"
         Top             =   225
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "yyyy"
         Format          =   16449539
         UpDown          =   -1  'True
         CurrentDate     =   37886
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   9225
         TabIndex        =   17
         Top             =   3150
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   5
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
            BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "busca"
               Object.ToolTipText     =   "Buscar"
            EndProperty
         EndProperty
         MouseIcon       =   "FrmClase.frx":08CA
      End
      Begin MSComCtl2.DTPicker TxtFechaInicio 
         Height          =   330
         Left            =   75
         TabIndex        =   18
         Tag             =   "Dato"
         Top             =   3900
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "yyyy"
         Format          =   16449537
         CurrentDate     =   37886
      End
      Begin MSComCtl2.DTPicker TxtFechaFinal 
         Height          =   330
         Left            =   75
         TabIndex        =   19
         Tag             =   "Dato"
         Top             =   4575
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "yyyy"
         Format          =   16449537
         CurrentDate     =   37886
      End
      Begin SIPROCURA.cCbo cboProvincia 
         Height          =   375
         Left            =   1890
         TabIndex        =   20
         Tag             =   "Dato"
         Top             =   810
         Width           =   2670
         _ExtentX        =   5027
         _ExtentY        =   661
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin SIPROCURA.cCbo cboRegion 
         Height          =   375
         Left            =   45
         TabIndex        =   21
         Tag             =   "Dato"
         Top             =   810
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   661
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin SIPROCURA.cCbo cboDistrito 
         Height          =   330
         Left            =   4635
         TabIndex        =   22
         Tag             =   "Dato"
         Top             =   810
         Width           =   3030
         _ExtentX        =   5741
         _ExtentY        =   582
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin SIPROCURA.cCbo cboNaturaleza 
         Height          =   330
         Left            =   3960
         TabIndex        =   48
         Tag             =   "Dato"
         Top             =   225
         Width           =   2670
         _ExtentX        =   5106
         _ExtentY        =   582
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin SIPROCURA.cCbo cboProceso 
         Height          =   330
         Left            =   6660
         TabIndex        =   49
         Tag             =   "Dato"
         Top             =   225
         Width           =   1950
         _ExtentX        =   4154
         _ExtentY        =   582
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Institución"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   5940
         TabIndex        =   51
         Top             =   2160
         Width           =   855
      End
      Begin VB.Label lblInstitucion_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   5895
         TabIndex        =   50
         Tag             =   "Dato"
         Top             =   2430
         Width           =   2895
      End
      Begin VB.Label lblTipoExpediente 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "&Tipo expediente"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   1485
         TabIndex        =   47
         Top             =   0
         Width           =   1455
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Demand&ante - Denunciante"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   45
         TabIndex        =   46
         Top             =   1170
         Width           =   2265
      End
      Begin VB.Label LblMateria_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   7695
         TabIndex        =   45
         Tag             =   "Dato"
         Top             =   585
         Width           =   4065
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Materia"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   7065
         TabIndex        =   44
         Top             =   585
         Width           =   585
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "&Expediente"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   7605
         TabIndex        =   43
         Top             =   0
         Width           =   1020
      End
      Begin VB.Label LblJuzgado_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   45
         TabIndex        =   42
         Tag             =   "Dato"
         Top             =   2415
         Width           =   2895
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Juzgado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   45
         TabIndex        =   41
         Top             =   2160
         Width           =   660
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Monto"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   10305
         TabIndex        =   40
         Top             =   0
         Width           =   690
      End
      Begin VB.Label lblEstado_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   8820
         TabIndex        =   39
         Tag             =   "0"
         Top             =   2415
         Width           =   2895
      End
      Begin VB.Label Estado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Estado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   8820
         TabIndex        =   38
         Top             =   2160
         Width           =   555
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Naturaleza"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   3960
         TabIndex        =   37
         Top             =   0
         Width           =   840
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Legajo"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   75
         TabIndex        =   36
         Top             =   0
         Width           =   540
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Demandado - Den&unciado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   2970
         TabIndex        =   35
         Top             =   1170
         Width           =   2115
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Distrito"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   4635
         TabIndex        =   34
         Tag             =   "No"
         Top             =   585
         Width           =   570
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Provincia"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   1890
         TabIndex        =   33
         Tag             =   "No"
         Top             =   585
         Width           =   705
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Región"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   45
         TabIndex        =   32
         Tag             =   "No"
         Top             =   585
         Width           =   555
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Parte C&ivil"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   5895
         TabIndex        =   31
         Top             =   1170
         Width           =   1080
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Proceso"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   6660
         TabIndex        =   30
         Top             =   0
         Width           =   645
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Deta&lle"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   1035
         TabIndex        =   29
         Top             =   3150
         Width           =   555
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Fiscalia"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   8820
         TabIndex        =   28
         Top             =   1170
         Width           =   525
      End
      Begin VB.Label LblFiscalia_ID 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   8820
         TabIndex        =   27
         Tag             =   "Dato"
         Top             =   1440
         Width           =   2895
      End
      Begin VB.Label LblSala_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   2970
         TabIndex        =   26
         Tag             =   "Dato"
         Top             =   2430
         Width           =   2895
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Sala"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   3015
         TabIndex        =   25
         Top             =   2160
         Width           =   315
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha inicio"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   75
         TabIndex        =   24
         Top             =   3675
         Width           =   930
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha final"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   225
         Left            =   75
         TabIndex        =   23
         Top             =   4350
         Width           =   900
      End
   End
   Begin VB.Frame FraVista 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      ForeColor       =   &H80000008&
      Height          =   450
      Left            =   2340
      TabIndex        =   1
      Top             =   7380
      Width           =   255
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   45
      TabIndex        =   2
      Top             =   6525
      Width           =   13260
      _ExtentX        =   23389
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   14
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "graba"
            Object.ToolTipText     =   "Grabar"
            Object.Tag             =   "actualiza"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "edita"
            Object.ToolTipText     =   "Editar"
            Object.Tag             =   "actualiza"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "cancela"
            Object.ToolTipText     =   "Cancelar"
            Object.Tag             =   "actualiza"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Buscar"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "elimina"
            Object.ToolTipText     =   "Eliminar"
            Object.Tag             =   "actualiza"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "tamaño"
            Object.ToolTipText     =   "Maximizar Grid"
            Object.Tag             =   "reporte"
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "seleccion"
            Object.ToolTipText     =   "Seleccionar todo"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporte"
            Object.ToolTipText     =   "Reporte"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "excel"
            Object.ToolTipText     =   "Exportar a MSExcel"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "word"
            Object.ToolTipText     =   "Exportar a MSWord"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "menu"
            Object.ToolTipText     =   "Mantenimiento"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1515
      Left            =   0
      TabIndex        =   4
      Top             =   4995
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   2672
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14286847
      HeadLines       =   1
      RowHeight       =   47
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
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
      SplitCount      =   2
      BeginProperty Split0 
         ScrollBars      =   1
         Size            =   216
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
      BeginProperty Split1 
         RecordSelectors =   0   'False
         Size            =   257
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StbEstado 
      Align           =   2  'Align Bottom
      Height          =   390
      Left            =   0
      TabIndex        =   5
      Top             =   7560
      Width           =   11790
      _ExtentX        =   20796
      _ExtentY        =   688
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   13934
            MinWidth        =   9701
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   2
            AutoSize        =   1
            Object.Width           =   6773
         EndProperty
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
   End
   Begin VB.Label LblMensaje 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "LblMensaje"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   240
      Left            =   3900
      TabIndex        =   3
      Top             =   6150
      Width           =   1080
   End
   Begin VB.Label LblConsulta 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   3750
      TabIndex        =   0
      Tag             =   "No"
      Top             =   7575
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
   Begin VB.Menu MnuMenu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu MnuConfiguracion 
         Caption         =   "Configuración"
      End
      Begin VB.Menu mnuParametros 
         Caption         =   "Parametros"
      End
      Begin VB.Menu MnuEliminados 
         Caption         =   "Legajos eliminados"
      End
      Begin VB.Menu mnuEstadisticaExpediente 
         Caption         =   "Estadisticas"
         Begin VB.Menu mnuEstadistica 
            Caption         =   "Por Estado"
            Index           =   0
         End
         Begin VB.Menu mnuEstadistica 
            Caption         =   "Por Proceso"
            Index           =   1
         End
         Begin VB.Menu mnuEstadistica 
            Caption         =   "Por Ubicación"
            Index           =   2
         End
      End
   End
End
Attribute VB_Name = "FrmExpediente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1
Private Grabar As Byte
Private Rs As ADODB.Recordset
Private ObjFunciones As ClsFunciones

Private Sub cboNaturaleza_Click()
    cboProceso.Borrar
    cboProceso.ID1 = cboNaturaleza.Codigo
    cboProceso.EjecutaConsulta (comboProceso)
End Sub

Private Sub cboProvincia_Click()
    cboDistrito.Borrar
    cboDistrito.ID1 = cboRegion.Codigo
    cboDistrito.ID2 = cboProvincia.Codigo
    cboDistrito.EjecutaConsulta comboDistrito
End Sub

Private Sub cboRegion_Click()
    cboProvincia.Borrar
    cboDistrito.Borrar
    cboProvincia.ID1 = cboRegion.Codigo
    cboProvincia.EjecutaConsulta comboProvincia
End Sub

Private Sub EventsHandler_RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)
    Select Case EventName
    Case "Seleccion"
        Dim ETablaUsada As ETipoTabla
        ETablaUsada = EventArgs(0)
        
        If ETablaUsada = tblMateria Then
            LblMateria_ID.Caption = EventArgs(2)
            LblMateria_ID.ToolTipText = EventArgs(2)
            LblMateria_ID.Tag = EventArgs(1)
        ElseIf ETablaUsada = tblFiscalia Then
            LblFiscalia_ID.Caption = EventArgs(2)
            LblFiscalia_ID.ToolTipText = EventArgs(2)
            LblFiscalia_ID.Tag = EventArgs(1)
        ElseIf ETablaUsada = tblJuzgado Then
            LblJuzgado_ID.Caption = EventArgs(2)
            LblJuzgado_ID.ToolTipText = EventArgs(2)
            LblJuzgado_ID.Tag = EventArgs(1)
        ElseIf ETablaUsada = tblSala Then
            LblSala_ID.Caption = EventArgs(2)
            LblSala_ID.ToolTipText = EventArgs(2)
            LblSala_ID.Tag = EventArgs(1)
        ElseIf ETablaUsada = tblEstado Then
            lblEstado_ID.Caption = EventArgs(2)
            lblEstado_ID.ToolTipText = EventArgs(2)
            lblEstado_ID.Tag = EventArgs(1)
        ElseIf ETablaUsada = tblInstitucion Then
            lblInstitucion_ID.Caption = EventArgs(2)
            lblInstitucion_ID.ToolTipText = EventArgs(2)
            lblInstitucion_ID.Tag = EventArgs(1)
        End If
    End Select
    
End Sub
Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Dim ObjReporte As New ClsReporte
    Select Case Button.Key
    Case "graba":
        Call PGraba
    Case "edita":
        Call PEdita
    Case "cancela":
        Call PCancela
    Case "elimina"
        Call PElimina
    Case "sale"
        Call PSale
    Case "menu":
        PopupMenu MnuMenu
    Case "correo":
        '              TConsulta.ID = 0
        '              TConsulta.NOMBRE = "Enviar mensaje"
        '              FrmMensaje.Show vbModal
        '              Call PMensaje(LblMensaje)
    Case "busca":
        
        If Barra.Buttons("tamaño").Image = "min" Then
            FrmConsulta.Show vbModal
            Exit Sub
        End If
        
        Dim ObjExpediente As New ClsExpediente, strCriterio As String
        strCriterio = ObjExpediente.CriterioExpediente(TxtExpediente.Text, _
        Val(TxtLegajo.Text), _
        TxtAño.Value, _
        Val(cboExpediente.Codigo), _
        TxtDemandante.Text, _
        TxtDemandado.Text, _
        TxtParteCivil.Text, _
        Val(cboNaturaleza.Codigo), _
        Val(cboProceso.Codigo), _
        Val(LblMateria_ID.Tag), _
        Val(LblFiscalia_ID.Tag), _
        Val(LblJuzgado_ID.Tag), _
        Val(LblSala_ID.Tag), _
        Val(lblInstitucion_ID.Tag), _
        Val(lblEstado_ID.Tag), _
        TxtDetalle.Text, _
        Val(cboRegion.Codigo), _
        Val(cboProvincia.Codigo), _
        Val(cboDistrito.Codigo))
        
        
        Set ObjExpediente = Nothing
        Call MuestraExpediente(strCriterio)
        LblConsulta.Caption = strCriterio
        Call BotonesMantenimiento(True)
        Call BotonesGrabar(False)
        If Rs.RecordCount = 0 Then
            Call BotonesMantenimiento(False)
        End If
        Call ObjFunciones.ActualizaObjeto(Me, True, True)
    Case "tamaño":
        DataGrid1.ZOrder
        If Barra.Buttons("tamaño").Image = "max" Then
            Barra.Buttons("tamaño").Value = tbrPressed
            Barra.Buttons("tamaño").Image = "min"
            Barra.Buttons("tamaño").ToolTipText = "Minimizar Grid"
        ElseIf Barra.Buttons("tamaño").Image = "min" Then
            Barra.Buttons("tamaño").Value = tbrUnpressed
            Barra.Buttons("tamaño").Image = "max"
            Barra.Buttons("tamaño").ToolTipText = "Maximizar Grid"
        End If
        Call PosicionarControles
    Case "seleccion":
        If Barra.Buttons("seleccion").Image = "s1" Then
            Barra.Buttons("seleccion").Value = tbrPressed 'tbrUnpressed
            Barra.Buttons("seleccion").Image = "s2"
            Barra.Buttons("seleccion").ToolTipText = "Seleccionar todos los registros"
            DataGrid1.BackColor = vbBlack
            DataGrid1.ForeColor = vbWhite
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Barra.Buttons("seleccion").Value = tbrUnpressed
            Barra.Buttons("seleccion").Image = "s1"
            Barra.Buttons("seleccion").ToolTipText = "Selecciona un registro"
            DataGrid1.BackColor = vbWhite
            DataGrid1.ForeColor = vbBlack
        End If
    Case "reporte":
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.Reporte(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.Reporte(LblConsulta.Caption)
        End If
    Case "word":
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.ReporteWord(" And Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteWord(LblConsulta.Caption)
        End If
    Case "excel":
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.ReporteExcel(" And Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteExcel(LblConsulta.Caption)
        End If
    Case "menu":
        PopupMenu MnuMenu
    End Select
    Form_Activate
    
End Sub
Private Sub MuestraExpediente(Optional strCriterio As String = "")
    Dim ObjExpediente As New ClsExpediente
    Set Rs = ObjExpediente.MuestraExpedientes(strCriterio)
    Set DataGrid1.DataSource = Rs
    
    With DataGrid1.Splits(0)
        
        .Columns(0).Width = 0
        
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        
        
        If tDefecto.CodigoTipoPrograma = 1 Then
            .Columns(3).Caption = "Tipo"
            .Columns(3).Width = 1650
        ElseIf tDefecto.CodigoTipoPrograma = 2 Then
            .Columns(3).Width = 0
        End If
        
        .Columns(3).WrapText = True
        '.Columns(3).Button = True
        .Columns(3).NumberFormat = "1"
        
        .Columns(4).Caption = "Legajo"
        .Columns(4).Width = 1110
        .Columns(4).WrapText = True
        
        .Columns(5).Caption = "Fecha In"
        .Columns(5).Width = 900
        .Columns(5).WrapText = True
        
        .Columns(6).Caption = "Fecha final"
        .Columns(6).Width = 900
        .Columns(6).WrapText = True
        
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
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0
        .Columns(32).Width = 0
        .Columns(33).Width = 0
        .Columns(34).Width = 0
        .Columns(35).Width = 0
        .Columns(36).Width = 0
        
        
    End With
    
    With DataGrid1.Splits(1)
        
        .Columns(0).Width = 0
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        .Columns(3).Width = 0
        .Columns(4).Width = 0
        .Columns(5).Width = 0
        .Columns(6).Width = 0
        
        .Columns(7).Caption = "Expediente"
        .Columns(7).Width = 1200
        .Columns(7).Button = True
        
        .Columns(8).Caption = "Naturaleza"
        .Columns(8).Width = 1500
        '.Columns(8).WrapText = True
        
        
        .Columns(9).Caption = "Proceso"
        .Columns(9).Width = 1500
        '.Columns(9).WrapText = True
        
        .Columns(10).Caption = "Materia"
        .Columns(10).Width = 2000
        .Columns(10).WrapText = True
        '.Columns(10).Button = True
        
        .Columns(11).Caption = "Demandante"
        .Columns(11).Width = 2000
        .Columns(11).WrapText = True
        .Columns(11).Button = True
        
        .Columns(12).Caption = "Demandado"
        .Columns(12).Width = 2000
        .Columns(12).WrapText = True
        .Columns(12).Button = True
        
        .Columns(13).Caption = "Parte Civil"
        .Columns(13).Width = 3000
        .Columns(13).WrapText = True
        .Columns(13).Button = True
        
        .Columns(14).Caption = "Juzgado"
        .Columns(14).Width = 2000
        .Columns(14).WrapText = True
        '.Columns(14).Button = True
        
        .Columns(15).Caption = "Fiscalia"
        .Columns(15).Width = 2000
        .Columns(15).WrapText = True
        '.Columns(15).Button = True
        
        .Columns(16).Caption = "Sala"
        .Columns(16).Width = 2000
        .Columns(16).WrapText = True
        '.Columns(16).Button = True
        
        
        .Columns(17).Caption = "Institución"
        .Columns(17).Width = 2000
        .Columns(17).WrapText = True
        
        .Columns(18).Caption = "Región"
        .Columns(18).Width = 1500
        .Columns(19).Caption = "Provincia"
        .Columns(19).Width = 2000
        .Columns(20).Caption = "Distrito"
        .Columns(20).Width = 2200
        
        .Columns(21).Caption = "Detalle"
        .Columns(21).Width = 6000
        .Columns(21).WrapText = True
        .Columns(21).Button = True
        
        .Columns(22).Caption = "Estado"
        .Columns(22).Width = 1500
        .Columns(22).WrapText = True
        '.Columns(22).Button = True
        
        .Columns(23).Caption = "Monto"
        .Columns(23).Width = 1000
        
        .Columns(24).Width = 0
        .Columns(25).Width = 0
        .Columns(26).Width = 0
        .Columns(27).Width = 0
        .Columns(28).Width = 0
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0
        .Columns(32).Width = 0
        .Columns(33).Width = 0
        .Columns(34).Width = 0
        .Columns(35).Width = 0
        .Columns(36).Width = 0
        
    End With
    DataGrid1.Caption = ObjExpediente.CantidadEncontrada(strCriterio) & " registro(s)"
End Sub

Public Sub BotonesMantenimiento(Estado As Boolean)
    
    
    Barra.Buttons("edita").Enabled = Estado
    Barra.Buttons("elimina").Enabled = Estado
    Barra.Buttons("reporte").Enabled = Estado
    Barra.Buttons("excel").Enabled = Estado
    Barra.Buttons("word").Enabled = Estado
    
    
    Barra.Buttons("seleccion").Enabled = Estado
    
    BarraCursor.Buttons("adelante").Enabled = Estado
    BarraCursor.Buttons("adelanteuno").Enabled = Estado
    BarraCursor.Buttons("atras").Enabled = Estado
    BarraCursor.Buttons("atrasuno").Enabled = Estado
    BarraCursor.Buttons("busca").Enabled = Not Estado
    
    Barra.Buttons("tamaño").Enabled = Estado
    
    If Grabar = 2 Then
        Barra.Buttons("busca").Enabled = False
    Else
        Barra.Buttons("busca").Enabled = True
    End If
    
End Sub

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
    Case "busca":
        FrmConsulta.Show vbModal
    End Select
End Sub



Private Sub PEdita()
    Grabar = 2
    Call MoverCursor
    
    
    Call BotonesMantenimiento(False)
    Call BotonesGrabar(True)
    
    DataGrid1.Enabled = False
    
    Barra.Buttons("tamaño").Value = tbrPressed
    Barra.Buttons("tamaño").Image = "max"
    Barra.Buttons("tamaño").ToolTipText = "Maximizar Grid"
    Barra.Buttons("tamaño").Enabled = False
    Call PosicionarControles
    
End Sub

Private Sub PElimina()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.RecordCount = 0 Then Exit Sub
    Dim ObjExpediente As New ClsExpediente, varResultado As String
    varResultado = ObjExpediente.EliminarExpediente(0 & Rs!Codigo, TUsuario.Codigo, TSistema.IDNombreMaquina, TSistema.IDUsuarioMaquina)
    Set ObjExpediente = Nothing
    If Trim(varResultado) = "" Then
        Call MuestraExpediente(LblConsulta.Caption)
        Call BotonesMantenimiento(True)
        Call BotonesGrabar(False)
        If Rs.RecordCount <= 0 Then
            Call BotonesMantenimiento(False)
        End If
        Call ObjFunciones.ActualizaObjeto(Me, True, True)
    Else
        MsgBox (varResultado)
    End If
    TxtAño.Value = Date
    TxtFechaInicio.Value = Date
    TxtFechaInicio.Value = Null
    TxtFechaFinal.Value = Date
    TxtFechaFinal.Value = Null
    
End Sub

Private Sub PGraba()
    
    Dim ObjExpediente As New ClsExpediente, intResultado As Integer
    intResultado = ObjExpediente.ActualizaExpediente(Grabar, _
    IIf(IsNull(TxtFechaInicio.Value), "", Format(TxtFechaInicio.Value, "yyyyMMdd")), IIf(IsNull(TxtFechaFinal.Value), "", Format(TxtFechaFinal.Value, "yyyyMMdd")), _
    Trim$(TxtExpediente.Text), _
    Val(Trim(TxtLegajo.Text)), _
    Year(Trim$(TxtAño.Value)), _
    Val(cboExpediente.Codigo), _
    Trim$(TxtDemandante.Text), _
    Trim$(TxtDemandado.Text), _
    Trim$(TxtParteCivil.Text), _
    Val(cboNaturaleza.Codigo), _
    Val(cboProceso.Codigo), _
    Val(LblMateria_ID.Tag), _
    Val(LblFiscalia_ID.Tag), _
    Val(LblJuzgado_ID.Tag), _
    Val(LblSala_ID.Tag), _
    Val(lblInstitucion_ID.Tag), _
    Val(lblEstado_ID.Tag), _
    Val(TxtMonto.Text), _
    Trim(TxtDetalle.Text), _
    Val(cboRegion.Codigo), _
    Val(cboProvincia.Codigo), _
    Val(cboDistrito.Codigo), _
    TUsuario.Codigo, _
    TSistema.IDNombreMaquina, _
    TSistema.IDUsuarioMaquina, Val(TxtCodigo.Text))
    Set ObjExpediente = Nothing
    If intResultado > 0 Then
        Call MuestraExpediente(Trim(LblConsulta.Caption))
        DataGrid1.Enabled = True
        Call ObjFunciones.ActualizaObjeto(Me, True, True)
        Grabar = 1
        Call BotonesGrabar(False)
        Call BotonesMantenimiento(True)
        TxtLegajo.Enabled = True
        TxtAño.Value = Date
        TxtFechaInicio.Value = Date
        TxtFechaInicio.Value = Null
        TxtFechaFinal.Value = Date
        TxtFechaFinal.Value = Null
    End If
    
End Sub

Private Sub PCancela()
    Grabar = 1
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    DataGrid1.Enabled = True
    If Rs.RecordCount = 0 Then
        Call BotonesMantenimiento(False)
    End If
    TxtLegajo.Enabled = True
    TxtAño.Enabled = True
    TxtAño.Value = Date
    TxtFechaInicio.Value = Date
    TxtFechaInicio.Value = Null
    TxtFechaFinal.Value = Date
    TxtFechaFinal.Value = Null
End Sub

Private Sub PSale()
    Dim Resp
    If Grabar = 2 Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            If Len(Trim(TxtCodigo.Text)) > 0 Then PGraba
        ElseIf Resp = vbCancel Then
            Exit Sub
        End If
    End If
    Unload Me
    Set Rs = Nothing
    Set ObjFunciones = Nothing
    Set FrmExpediente = Nothing
    End
End Sub

Private Sub PosicionarControles()
    
    If Me.WindowState = 1 Then Exit Sub
    Dim varGrid As Double, varGrid2 As Double
    
    varGrid = (Me.Height - 50) - (Fra.Height + Barra.Height + StbEstado.Height + 400)
    varGrid2 = (Me.Height - 50) - (Barra.Height + StbEstado.Height + 400)
    
    If Barra.Buttons("tamaño").Image = "max" Then
        Fra.Move 0, 0
        DataGrid1.Move 0, Fra.Top + Fra.Height, Me.Width - 100, varGrid
        Barra.Move 0, Fra.Height + DataGrid1.Height + 20 ', Me.Width - 100
    ElseIf Barra.Buttons("tamaño").Image = "min" Then
        Fra.Move 0, 0
        DataGrid1.Move 0, 0, Me.Width - 100, varGrid2
        Barra.Move 0, DataGrid1.Height + 20 ', Me.Width - 100
    End If
    
End Sub

Private Sub DataGrid1_ButtonClick(ByVal ColIndex As Integer)
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    Dim dlg As clsModal       '//Subclase
    Dim vm As IVolatilModal  '//Superclase
    
    Set dlg = New clsModal
    Set vm = dlg
    With vm
        .Titulo = DataGrid1.Columns(ColIndex).DataField
        .Texto = DataGrid1.Columns(ColIndex).Text
        .ShowDialog
        If .Acepta Then
            Dim ObjExpediente As ClsExpediente
            Set ObjExpediente = New ClsExpediente
            ObjExpediente.Update DataGrid1.Columns(ColIndex).DataField, _
            DataGrid1.Columns(0).Text, .Texto
            MuestraExpediente LblConsulta.Caption
            Set ObjExpediente = Nothing
        End If
    End With
    Set dlg = Nothing
    Form_Activate
    
End Sub

Private Sub DataGrid1_DblClick()
    '  If Rs.State = adStateClosed Then Exit Sub
    '  If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    '  If Glo.PRIVILEGIOMENSAJE = True Then
    '
    '     TConsulta.ID = 0 & Rs!CODIGO
    '     TConsulta.NOMBRE = "Legajo : " & Rs!legajocompleto & "  Expediente : " & Rs!Expediente
    '     FraVista.ZOrder
    '     FraVista.Move 0, 0, 17000, 17000
    '     FrmMensaje.Show vbModal
    '     FraVista.Move 0, 0, 0, 0
    '     Call PMensaje(LblMensaje)
    '
    '  End If
End Sub

Private Sub DataGrid1_HeadClick(ByVal ColIndex As Integer)
    On Error GoTo ControlErrores
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    Rs.Sort = DataGrid1.Columns(ColIndex).DataField
    Rs.MoveFirst
    DataGrid1.Refresh
    Exit Sub
ControlErrores:
    MsgBox (Err.Description)
    
    
End Sub



Private Sub Form_Activate()
    FraVista.Move 0, 0, 0, 0
    
End Sub

Private Sub Form_DblClick()
    FraVista.Move 0, 0, 0, 0
End Sub

Private Sub Form_Deactivate()
    FraVista.ZOrder
    FraVista.Move 0, 0, 17000, 17000
End Sub

Private Sub Form_Initialize()
    DataGrid1.Splits(0).Size = 185
    DataGrid1.Splits(0).AllowSizing = False
    DataGrid1.Splits(0).SizeMode = dbgExact
    
    DataGrid1.Splits(1).Size = 2
    '  DataGrid1.Splits(1).AllowSizing = False
    ' DataGrid1.Splits(1).SizeMode = dbgExact
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("graba").Image = "graba"
    Barra.Buttons("edita").Image = "edita"
    Barra.Buttons("cancela").Image = "cancela"
    Barra.Buttons("busca").Image = "busca"
    Barra.Buttons("elimina").Image = "elimina"
    'Barra.Buttons("correo").Image = "correo"
    Barra.Buttons("tamaño").Image = "max"
    Barra.Buttons("seleccion").Image = "s1"
    Barra.Buttons("reporte").Image = "reporte"
    Barra.Buttons("excel").Image = "excel"
    Barra.Buttons("word").Image = "word"
    Barra.Buttons("sale").Image = "sale"
    Barra.Buttons("menu").Image = "menu"
    
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    BarraCursor.Buttons("adelante").Image = "adelante"
    BarraCursor.Buttons("busca").Image = "busca"
    
    If tDefecto.CodigoTipoPrograma = 1 Then
        cboExpediente.EjecutaConsulta comboExpediente
        cboExpediente.Ancho 250
    ElseIf tDefecto.CodigoTipoPrograma = 2 Then
        lblTipoExpediente.Visible = False
        cboExpediente.Visible = False
    End If
    
    cboNaturaleza.EjecutaConsulta comboNaturaleza
    cboNaturaleza.Ancho 250
    
    cboRegion.EjecutaConsulta comboRegion
    
    Set Rs = New ADODB.Recordset
    Set ObjFunciones = New ClsFunciones
    
    StbEstado.Panels(1).Text = TUsuario.NombreCompleto
    
    If tDefecto.CodigoTipoPrograma = 1 Then
        Me.Caption = "SIPROCURA - EXPEDIENTES DEL JURADO NACIONAL DE ELECCIONES"
    ElseIf tDefecto.CodigoTipoPrograma = 2 Then
        Me.Caption = "SIPROCURA - EXPEDIENTES DEL TRIBUNAL CONSITUCIONAL"
    End If
    'Fin de Mostrar Expeideentes normales o Constitucionales
    
    Grabar = 1
    MuestraExpediente
    TxtAño.Value = Date
    TxtFechaInicio.Value = Date
    TxtFechaInicio.Value = Null
    TxtFechaFinal.Value = Date
    TxtFechaFinal.Value = Null
    
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    Call ObjFunciones.QuitarMenuFormulario(Me.hwnd)
    
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    mnuParametros.Visible = tDefecto.PrivilegioAdministrador
    mnuEstadisticaExpediente.Visible = tDefecto.PrivilegioReporte
    
    If Rs.RecordCount <= 0 Then
        Call BotonesMantenimiento(False)
    End If
End Sub

Private Sub BotonesGrabar(Estado As Boolean)
    'Barra.Buttons("graba").Enabled = Estado
    Barra.Buttons("cancela").Enabled = Estado
End Sub
Private Sub MoverCursor()
    
    If Rs.State = adStateClosed Then Exit Sub
    If Rs.EOF = True Or Rs.BOF = True Then Exit Sub
    
    TxtCodigo.Text = "" & Rs!Codigo
    
    
    TxtExpediente.Text = "" & Rs!Expediente
    TxtAño.Value = "01/01/" & Rs!año
    TxtLegajo.Text = "" & Rs!legajo
    cboExpediente.Codigo = " " & Rs!IDTipo
    
    TxtMonto.Text = "" & Rs!monto
    
    TxtDemandante.Text = "" & Rs!demandante
    TxtDemandado.Text = "" & Rs!demandado
    TxtParteCivil.Text = "" & Rs!partecivil
    
    LblMateria_ID.Caption = " " & Rs!Materia
    LblMateria_ID.ToolTipText = " " & Rs!Materia
    LblMateria_ID.Tag = "" & Rs!idmateria
    
    LblJuzgado_ID.Caption = " " & Rs!Juzgado
    LblJuzgado_ID.ToolTipText = " " & Rs!Juzgado
    LblJuzgado_ID.Tag = "" & Rs!idjuzgado
    
    LblFiscalia_ID.Caption = " " & Rs!fiscalia
    LblFiscalia_ID.ToolTipText = " " & Rs!fiscalia
    LblFiscalia_ID.Tag = "" & Rs!idfiscalia
    
    LblSala_ID.Caption = " " & Rs!Sala
    LblSala_ID.ToolTipText = " " & Rs!Sala
    LblSala_ID.Tag = "" & Rs!idsala
    
    cboNaturaleza.Codigo = 0 & Rs!idnaturaleza
    
    lblEstado_ID.Caption = " " & Rs!Estado
    lblEstado_ID.ToolTipText = " " & Rs!Estado
    lblEstado_ID.Tag = "" & Rs!IDESTADO
    
    cboProceso.Codigo = 0 & Rs!idproceso
    cboRegion.Codigo = 0 & Rs!IDREGION
    cboProvincia.Codigo = 0 & Rs!IDPROVINCIA
    cboDistrito.Codigo = 0 & Rs!IDDISTRITO
    
    TxtDetalle.Text = "" & Rs!DETALLE
    
    
    If Not IsNull(Rs!fechainicio) Then
        
        Dim tx_fecha_inicio As String
        tx_fecha_inicio = "" & Rs!fechainicio
        If Len(tx_fecha_inicio) = 8 Then
            tx_fecha_inicio = Mid(tx_fecha_inicio, 7, 2) & "/" & Mid(tx_fecha_inicio, 5, 2) & "/" & Mid(tx_fecha_inicio, 1, 4)
            TxtFechaInicio.Value = tx_fecha_inicio
        End If
    End If
    
    If Not IsNull(Rs!fechafinal) Then
      Dim tx_fecha_final As String
        tx_fecha_final = "" & Rs!fechafinal
        If Len(tx_fecha_final) = 8 Then
            tx_fecha_final = Mid(tx_fecha_final, 7, 2) & "/" & Mid(tx_fecha_final, 5, 2) & "/" & Mid(tx_fecha_final, 1, 4)
            TxtFechaFinal.Value = tx_fecha_final
        End If
    End If
    
    
End Sub



Private Sub Form_Resize()
    Call PosicionarControles
End Sub




Private Sub LblEstado_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblEstado, True
        Set di = Nothing
        Set EventsHandler = Nothing
    Else
        lblEstado_ID.Tag = ""
        lblEstado_ID.ToolTipText = ""
        lblEstado_ID.Caption = ""
    End If
End Sub

Private Sub LblFiscalia_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblFiscalia, True
        Set di = Nothing
        Set EventsHandler = Nothing
    Else
        LblFiscalia_ID.Caption = ""
        LblFiscalia_ID.ToolTipText = ""
        LblFiscalia_ID.Tag = ""
    End If
    
End Sub

Private Sub lblInstitucion_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblInstitucion, True
        Set di = Nothing
        Set EventsHandler = Nothing
    Else
        lblInstitucion_ID.Tag = ""
        lblInstitucion_ID.ToolTipText = ""
        lblInstitucion_ID.Caption = ""
    End If
End Sub

Private Sub LblJuzgado_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblJuzgado, True
        Set di = Nothing
        Set EventsHandler = Nothing
    Else
        LblJuzgado_ID.Tag = ""
        LblJuzgado_ID.Caption = ""
        LblJuzgado_ID.ToolTipText = ""
    End If
End Sub

Private Sub LblMateria_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    
    If Button = 1 Then
        
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblMateria, True
        Set di = Nothing
        Set EventsHandler = Nothing
        
    Else
        
        LblMateria_ID.Caption = ""
        LblMateria_ID.ToolTipText = ""
        LblMateria_ID.Tag = ""
        
    End If
    
End Sub

Private Sub LblMensaje_Change()
    
    If Val(Trim(LblMensaje.Tag)) <> 0 Then
        LblMensaje.ForeColor = vbRed
        
    Else
        LblMensaje.ForeColor = vbBlue
    End If
    
End Sub

Private Sub LblMensaje_DblClick()
    '
    '  If Val(Trim(LblMensaje.Tag)) = 0 Then Exit Sub
    '  Call PActualiza(SQLParams(" AND Expediente.codigo IN " & _
    '  "(SELECT idexpediente FROM Mensaje WHERE Mensaje.idrecepcion = '?' AND Mensaje.leido = 0 )", Glo.IDPersonal))
    '  DataGrid1.Caption = DataGrid1.Caption & "(Con Mensaje)"
End Sub

Private Sub LblSala_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.Abrir "frmTipos", tblSala, True
        Set di = Nothing
        Set EventsHandler = Nothing
    Else
        LblSala_ID.Tag = ""
        LblSala_ID.Caption = ""
        LblSala_ID.ToolTipText = ""
    End If
End Sub

Private Sub MnuConfiguracion_Click()
    Dim FrmConfiguracion As FrmConfiguracion
    Set FrmConfiguracion = New FrmConfiguracion
    FrmConfiguracion.Show vbModal
End Sub

Private Sub MnuEliminados_Click()
    FrmEliminado.Show vbModal
End Sub

Private Sub mnuEstadistica_Click(Index As Integer)
    
    Dim ObjReporte As ClsReporte
    Set ObjReporte = New ClsReporte
    
    Select Case Index
    Case 0:
        ObjReporte.Estadistica 1
    Case 1:
        ObjReporte.Estadistica 2
    Case 2:
        ObjReporte.Estadistica 3
    End Select
    
    
End Sub

Private Sub mnuParametros_Click()
    Dim frmParametros As frmParametros
    Set frmParametros = New frmParametros
    frmParametros.Show vbModal
End Sub

Private Sub TxtLegajo_KeyPress(KeyAscii As Integer)
    KeyAscii = ObjFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtMonto_KeyPress(KeyAscii As Integer)
    KeyAscii = ObjFunciones.Numeros(KeyAscii)
End Sub
