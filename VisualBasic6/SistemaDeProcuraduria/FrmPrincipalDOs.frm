VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmExpedienteDos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "SIPROCURA-Tribunal Constitucional"
   ClientHeight    =   8025
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   12135
   Icon            =   "FrmPrincipalDOs.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8025
   ScaleWidth      =   12135
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraVista 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      ForeColor       =   &H80000008&
      Height          =   450
      Left            =   3000
      TabIndex        =   42
      Top             =   7650
      Width           =   255
   End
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
      Height          =   5085
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12090
      Begin VB.TextBox TxtExpediente 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   825
         Left            =   9825
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   8
         Tag             =   "Dato"
         Top             =   225
         Width           =   2265
      End
      Begin VB.TextBox TxtDemandante 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   800
         Left            =   3150
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   1275
         Width           =   2950
      End
      Begin VB.TextBox TxtMonto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   9000
         MaxLength       =   8
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   225
         Width           =   750
      End
      Begin VB.TextBox TxtLegajo 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   75
         MaxLength       =   4
         TabIndex        =   5
         Tag             =   "Dato"
         Top             =   225
         Width           =   560
      End
      Begin VB.TextBox TxtDetalle 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1890
         Left            =   1605
         MaxLength       =   8000
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Tag             =   "Dato"
         Top             =   3150
         Width           =   10470
      End
      Begin VB.TextBox TxtDemandado 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   800
         Left            =   6150
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Tag             =   "Dato"
         Top             =   1275
         Width           =   2950
      End
      Begin VB.TextBox TxtParteCivil 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   800
         Left            =   9150
         MaxLength       =   480
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Tag             =   "Dato"
         Top             =   1275
         Width           =   2950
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
         Left            =   750
         TabIndex        =   1
         Tag             =   "Dato"
         Top             =   -75
         Visible         =   0   'False
         Width           =   420
      End
      Begin MSComCtl2.DTPicker TxtAño 
         Height          =   330
         Left            =   630
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   225
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "yyyy"
         Format          =   58654723
         UpDown          =   -1  'True
         CurrentDate     =   37886
      End
      Begin MSComctlLib.Toolbar BarraCursor 
         Height          =   330
         Left            =   9225
         TabIndex        =   10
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
         MouseIcon       =   "FrmPrincipalDOs.frx":000C
      End
      Begin MSComCtl2.DTPicker TxtFechaInicio 
         Height          =   330
         Left            =   75
         TabIndex        =   11
         Tag             =   "Dato"
         Top             =   3900
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "yyyy"
         Format          =   58654721
         CurrentDate     =   37886
      End
      Begin MSComCtl2.DTPicker TxtFechaFinal 
         Height          =   330
         Left            =   75
         TabIndex        =   12
         Tag             =   "Dato"
         Top             =   4575
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   582
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CheckBox        =   -1  'True
         CustomFormat    =   "yyyy"
         Format          =   58654721
         CurrentDate     =   37886
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Demand&ante - Denunciante"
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
         Left            =   3150
         TabIndex        =   41
         Top             =   1050
         Width           =   2280
      End
      Begin VB.Label LblMateria_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   800
         Left            =   105
         TabIndex        =   40
         Tag             =   "0"
         Top             =   1275
         Width           =   2950
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Materia"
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
         Left            =   105
         TabIndex        =   39
         Top             =   1050
         Width           =   600
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "&Expediente"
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
         Height          =   270
         Left            =   9900
         TabIndex        =   38
         Top             =   0
         Width           =   1080
      End
      Begin VB.Label LblJuzgado_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   3150
         TabIndex        =   37
         Tag             =   "0"
         Top             =   2325
         Width           =   2955
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Juzgado"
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
         Left            =   3150
         TabIndex        =   36
         Top             =   2100
         Width           =   690
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Monto"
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
         Height          =   210
         Left            =   9000
         TabIndex        =   35
         Top             =   0
         Width           =   690
      End
      Begin VB.Label LblEstado_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   9150
         TabIndex        =   34
         Tag             =   "0"
         Top             =   2325
         Width           =   2895
      End
      Begin VB.Label Estado 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Estado"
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
         Left            =   9150
         TabIndex        =   33
         Top             =   2100
         Width           =   585
      End
      Begin VB.Label LblNaturaleza_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3960
         TabIndex        =   32
         Tag             =   "0"
         Top             =   225
         Width           =   2850
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Naturaleza"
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
         Left            =   3960
         TabIndex        =   31
         Top             =   0
         Width           =   885
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Legajo"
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
         TabIndex        =   30
         Top             =   0
         Width           =   570
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Demandado - Den&unciado"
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
         Left            =   6150
         TabIndex        =   29
         Top             =   1050
         Width           =   2190
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Distrito"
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
         Left            =   5880
         TabIndex        =   28
         Tag             =   "No"
         Top             =   675
         Width           =   585
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Provincia"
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
         Left            =   2640
         TabIndex        =   27
         Tag             =   "No"
         Top             =   675
         Width           =   750
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Región"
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
         Left            =   105
         TabIndex        =   26
         Tag             =   "No"
         Top             =   675
         Width           =   600
      End
      Begin VB.Label LblDistrito_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   6480
         TabIndex        =   25
         Tag             =   "0"
         Top             =   675
         Width           =   3270
      End
      Begin VB.Label LblProvincia_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3480
         TabIndex        =   24
         Tag             =   "0"
         Top             =   675
         Width           =   2295
      End
      Begin VB.Label LblRegion_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   750
         TabIndex        =   23
         Tag             =   "0"
         Top             =   675
         Width           =   1785
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Parte C&ivil"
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
         Height          =   210
         Left            =   9150
         TabIndex        =   22
         Top             =   1050
         Width           =   1080
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Proceso"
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
         Left            =   6840
         TabIndex        =   21
         Top             =   0
         Width           =   690
      End
      Begin VB.Label LblProceso_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6840
         TabIndex        =   20
         Tag             =   "0"
         Top             =   225
         Width           =   2070
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Deta&lle"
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
         Left            =   105
         TabIndex        =   19
         Top             =   3210
         Width           =   585
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Fiscalia"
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
         Left            =   105
         TabIndex        =   18
         Top             =   2100
         Width           =   645
      End
      Begin VB.Label LblFiscalia_ID 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   105
         TabIndex        =   17
         Tag             =   "0"
         Top             =   2325
         Width           =   2955
      End
      Begin VB.Label LblSala_ID 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   6150
         TabIndex        =   16
         Tag             =   "0"
         Top             =   2325
         Width           =   2955
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "&Sala"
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
         Left            =   6150
         TabIndex        =   15
         Top             =   2100
         Width           =   375
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha inicio"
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
         TabIndex        =   14
         Top             =   3675
         Width           =   990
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
         TabIndex        =   13
         Top             =   4350
         Width           =   900
      End
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   0
      TabIndex        =   43
      Top             =   7125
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
            Object.Tag             =   "Graba"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "edita"
            Object.ToolTipText     =   "Editar"
            Object.Tag             =   "Edita"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "cancela"
            Object.ToolTipText     =   "Cancelar"
            Object.Tag             =   "Edita"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Buscar"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "elimina"
            Object.ToolTipText     =   "Eliminar"
            Object.Tag             =   "Elimina"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "tamaño"
            Object.ToolTipText     =   "Maximizar Grid"
            Object.Width           =   1e-4
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "seleccion"
            Object.ToolTipText     =   "Seleccionar todo"
            Object.Tag             =   "Seleccion"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporte"
            Object.ToolTipText     =   "Reporte"
            Object.Tag             =   "Reporte"
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "excel"
            Object.ToolTipText     =   "Exportar a MSExcel"
            Object.Tag             =   "Excel"
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
            Key             =   "word"
            Object.ToolTipText     =   "Exportar a MSWord"
            Object.Tag             =   "Word"
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "salir"
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1515
      Left            =   75
      TabIndex        =   44
      Top             =   5100
      Width           =   11985
      _ExtentX        =   21140
      _ExtentY        =   2672
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14286847
      HeadLines       =   1
      RowHeight       =   40
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
      Height          =   345
      Left            =   0
      TabIndex        =   45
      Top             =   7680
      Width           =   12135
      _ExtentX        =   21405
      _ExtentY        =   609
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   14225
            MinWidth        =   9701
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   2
            AutoSize        =   1
            Object.Width           =   7064
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label LblConsulta 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   3750
      TabIndex        =   47
      Tag             =   "No"
      Top             =   7575
      Visible         =   0   'False
      Width           =   285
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
      TabIndex        =   46
      Top             =   6150
      Width           =   1080
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "FrmExpedienteDos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Grabar As Byte
Private Rs As ADODB.Recordset
Private ObjFunciones As ClsFunciones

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
        
        Dim ObjExpediente As New ClsExpediente, varCriterio As String
        varCriterio = ObjExpediente.CriterioExpediente(TxtExpediente.Text, _
        Val(TxtLegajo.Text), _
        TxtAño.Value, _
        0, _
        TxtDemandante.Text, _
        TxtDemandado.Text, _
        TxtParteCivil.Text, _
        Val(LblNaturaleza_ID.Tag), _
        Val(LblProceso_ID.Tag), _
        Val(LblMateria_ID.Tag), _
        Val(LblFiscalia_ID.Tag), _
        Val(LblJuzgado_ID.Tag), _
        Val(LblSala_ID.Tag), _
        Val(LblEstado_ID.Tag), _
        TxtDetalle.Text, _
        Val(LblRegion_ID.Tag), _
        Val(LblProvincia_ID.Tag), _
        Val(LblDistrito_ID.Tag))
        
        
        Set ObjExpediente = Nothing
        Call MuestraExpediente(varCriterio)
        LblConsulta.Caption = varCriterio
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
            Call ObjReporte.ReporteWord(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteWord(LblConsulta.Caption)
        End If
    Case "excel":
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.ReporteExcel(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteExcel(LblConsulta.Caption)
        End If
        
    End Select
    Form_Activate
End Sub
Private Sub MuestraExpediente(Optional strCriterio As String = "")
    Dim ObjExpediente As ClsExpediente
    Set ObjExpediente = New ClsExpediente
    Set Rs = ObjExpediente.MuestraExpedientes(strCriterio)
    Set DataGrid1.DataSource = Rs
    
    With DataGrid1.Splits(0)
        
        .Columns(0).Width = 0
        
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        
        
        .Columns(3).Width = 0
        .Columns(3).WrapText = True
        .Columns(3).Button = True
        .Columns(3).NumberFormat = "1"
        
        .Columns(4).Caption = "Legajo"
        .Columns(4).Width = 1000
        .Columns(4).WrapText = True
        
        .Columns(5).Caption = "Fecha In"
        .Columns(5).Width = 1000
        
        .Columns(6).Caption = "Fecha final"
        .Columns(6).Width = 1000
        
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
        .Columns(37).Width = 0
        .Columns(38).Width = 0
        .Columns(39).Width = 0
        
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
        .Columns(8).WrapText = True
        
        
        .Columns(9).Caption = "Proceso"
        .Columns(9).Width = 1500
        .Columns(9).WrapText = True
        
        .Columns(10).Caption = "Materia"
        .Columns(10).Width = 2000
        .Columns(10).WrapText = True
        .Columns(10).Button = True
        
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
        .Columns(14).Button = True
        
        .Columns(15).Caption = "Fiscalia"
        .Columns(15).Width = 2000
        .Columns(15).WrapText = True
        .Columns(15).Button = True
        
        .Columns(16).Caption = "Sala"
        .Columns(16).Width = 2000
        .Columns(16).WrapText = True
        .Columns(16).Button = True
        
        .Columns(17).Caption = "Región"
        .Columns(17).Width = 1500
        .Columns(18).Caption = "Provincia"
        .Columns(18).Width = 2000
        .Columns(19).Caption = "Distrito"
        .Columns(19).Width = 2200
        
        .Columns(20).Caption = "Detalle"
        .Columns(20).Width = 6000
        .Columns(20).WrapText = True
        .Columns(20).Button = True
        
        .Columns(21).Caption = "Estado"
        .Columns(21).Width = 1500
        .Columns(21).WrapText = True
        .Columns(21).Button = True
        
        .Columns(22).Caption = "Monto"
        .Columns(22).Width = 1000
        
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
        
        If Glo.PRIVILEGIOCAMBIO = True Then
            
            .Columns(34).Caption = "Fecha Ingreso"
            .Columns(34).Width = 2000
            .Columns(34).WrapText = True
            .Columns(35).Caption = "Usuario"
            .Columns(35).Width = 2000
            .Columns(35).WrapText = True
            .Columns(36).Caption = "Maquina"
            .Columns(36).Width = 2000
            .Columns(36).WrapText = True
            
            .Columns(37).Caption = "Fecha Edición"
            .Columns(37).Width = 1500
            .Columns(37).WrapText = True
            
            .Columns(38).Caption = "Usuario"
            .Columns(38).Width = 2000
            .Columns(38).WrapText = True
            .Columns(39).Caption = "Maquina"
            .Columns(39).Width = 2000
            .Columns(39).WrapText = True
            
        Else
            
            .Columns(34).Width = 0
            .Columns(35).Width = 0
            .Columns(36).Width = 0
            .Columns(37).Width = 0
            .Columns(38).Width = 0
            .Columns(39).Width = 0
            
        End If
    End With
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
    varResultado = ObjExpediente.EliminarExpediente(0 & Rs!Codigo, Glo.IDPersonal, Glo.IDMaquina, Glo.IDUsuario)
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
    Dim ObjExpediente As New ClsExpediente, varResultado As String
    varResultado = ObjExpediente.ActualizaExpediente(Grabar, _
    IIf(IsNull(TxtFechaInicio.Value), "NULL", "'" & TxtFechaInicio.Value & "'"), IIf(IsNull(TxtFechaFinal.Value), "NULL", "'" & TxtFechaFinal.Value & "'"), _
    Trim$(TxtExpediente.Text), _
    Val(Trim(TxtLegajo.Text)), _
    Year(Trim$(TxtAño.Value)), _
    0, _
    Trim$(TxtDemandante.Text), _
    Trim$(TxtDemandado.Text), _
    Trim$(TxtParteCivil.Text), _
    Val(LblNaturaleza_ID.Tag), _
    Val(LblProceso_ID.Tag), _
    Val(LblMateria_ID.Tag), _
    Val(LblFiscalia_ID.Tag), _
    Val(LblJuzgado_ID.Tag), _
    Val(LblSala_ID.Tag), _
    Val(LblEstado_ID.Tag), _
    Val(TxtMonto.Text), _
    Trim(TxtDetalle.Text), _
    Val(LblRegion_ID.Tag), _
    Val(LblProvincia_ID.Tag), _
    Val(LblDistrito_ID.Tag), _
    Glo.IDPersonal, _
    Glo.IDMaquina, _
    Glo.IDUsuario, _
    Val(TxtCodigo.Text), False)
    Set ObjExpediente = Nothing
    If Trim(varResultado) = "" Then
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
    Else
        MsgBox (varResultado)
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
    If PickGrid("Expediente", _
    DataGrid1.Columns(ColIndex).DataField, _
    DataGrid1.Columns(0).Text, _
    DataGrid1.Columns(ColIndex).Text, _
    DataGrid1.Columns(4).Text) = True Then
    Call MuestraExpediente(LblConsulta.Caption)
    
End If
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
    DataGrid1.Splits(0).Size = 100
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
        
    BarraCursor.ImageList = FrmDibujos.Image16
    BarraCursor.Buttons("atras").Image = "atras"
    BarraCursor.Buttons("atrasuno").Image = "atrasuno"
    BarraCursor.Buttons("adelanteuno").Image = "adelanteuno"
    BarraCursor.Buttons("adelante").Image = "adelante"
    BarraCursor.Buttons("busca").Image = "busca"
    
    Set Rs = New ADODB.Recordset
    Set ObjFunciones = New ClsFunciones
    
    StbEstado.Panels(1).Text = TUsuario.NombreCompleto
        
    'Fin de Mostrar Expeideentes normales o Constitucionales
    
    Grabar = 1
    Call MuestraExpediente
    TxtAño.Value = Date
    TxtFechaInicio.Value = Date
    TxtFechaInicio.Value = Null
    TxtFechaFinal.Value = Date
    TxtFechaFinal.Value = Null
    
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    Call ObjFunciones.QuitarMenuFormulario(Me.hwnd)
    
    Call BotonesMantenimiento(True)
    Call BotonesGrabar(False)
    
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
    
    LblNaturaleza_ID.Caption = " " & Rs!Naturaleza
    LblNaturaleza_ID.ToolTipText = " " & Rs!Naturaleza
    LblNaturaleza_ID.Tag = "" & Rs!idnaturaleza
    
    LblEstado_ID.Caption = " " & Rs!Estado
    LblEstado_ID.ToolTipText = " " & Rs!Estado
    LblEstado_ID.Tag = "" & Rs!IDESTADO
    
    LblProceso_ID.Caption = " " & Rs!Proceso
    LblProceso_ID.ToolTipText = " " & Rs!Proceso
    LblProceso_ID.Tag = "" & Rs!idproceso
    
    LblRegion_ID.Caption = " " & Rs!Region
    LblRegion_ID.ToolTipText = " " & Rs!Region
    LblRegion_ID.Tag = "" & Rs!IDREGION
    
    LblProvincia_ID.Caption = " " & Rs!Provincia
    LblProvincia_ID.ToolTipText = " " & Rs!Provincia
    LblProvincia_ID.Tag = "" & Rs!IDPROVINCIA
    
    LblDistrito_ID.Caption = " " & Rs!Distrito
    LblDistrito_ID.ToolTipText = " " & Rs!Distrito
    LblDistrito_ID.Tag = "" & Rs!IDDISTRITO
    
    TxtDetalle.Text = "" & Rs!DETALLE
    
    If Not IsNull(Rs!fechainicio) Then
        TxtFechaInicio.Value = Rs!fechainicio
    End If
    
    If Not IsNull(Rs!fechafinal) Then
        TxtFechaFinal.Value = Rs!fechafinal
    End If
    
    
End Sub



Private Sub Form_Resize()
    Call PosicionarControles
End Sub


Private Sub LblDistrito_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        If Val(Trim(LblProvincia_ID.Tag)) = 0 Then Exit Sub
        TConsulta.IDDefecto = Val(Trim(LblDistrito_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblDistrito_ID.Caption)
        
        TConsulta.ID = Val(Trim(LblRegion_ID.Tag))
        TConsulta.IDD = Val(Trim(LblProvincia_ID.Tag))
        TConsulta.Tabla = TblDistrito
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblDistrito_ID.Tag = TConsulta.ID
            LblDistrito_ID.Caption = TConsulta.Valor
            LblDistrito_ID.ToolTipText = TConsulta.Valor
        End If
    ElseIf Button = 2 Then
        LblDistrito_ID.Tag = 0
        LblDistrito_ID.Caption = ""
        LblDistrito_ID.ToolTipText = ""
    End If
End Sub

Private Sub LblEstado_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        TConsulta.Tabla = TblEstado
        FrmClase.Show vbModal
        If TConsulta.Pin = True Then
            LblEstado_ID.Tag = TConsulta.ID
            LblEstado_ID.Caption = TConsulta.Valor
            LblEstado_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblEstado_ID.Tag = ""
        LblEstado_ID.ToolTipText = ""
        LblEstado_ID.Caption = ""
    End If
End Sub

Private Sub LblFiscalia_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        TConsulta.Tabla = TblFiscalia
        FrmClase.Show vbModal
        If TConsulta.Pin = True Then
            LblFiscalia_ID.Tag = TConsulta.ID
            LblFiscalia_ID.Caption = "" & TConsulta.Valor
            LblFiscalia_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblFiscalia_ID.Caption = ""
        LblFiscalia_ID.ToolTipText = ""
        LblFiscalia_ID.Tag = ""
    End If
    
End Sub

Private Sub LblJuzgado_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        TConsulta.Tabla = tblJuzgado
        FrmClase.Show vbModal
        If TConsulta.Pin = True Then
            LblJuzgado_ID.Tag = TConsulta.ID
            LblJuzgado_ID.Caption = TConsulta.Valor
            LblJuzgado_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblJuzgado_ID.Tag = ""
        LblJuzgado_ID.Caption = ""
        LblJuzgado_ID.ToolTipText = ""
    End If
End Sub

Private Sub LblMateria_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        TConsulta.Tabla = TblMateria
        FrmClase.Show vbModal
        If TConsulta.Pin = True Then
            LblMateria_ID.Tag = TConsulta.ID
            LblMateria_ID.Caption = "" & TConsulta.Valor
            LblMateria_ID.ToolTipText = TConsulta.Valor
        End If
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

Private Sub LblNaturaleza_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    
    If Button = 1 Then
        TConsulta.IDDefecto = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblNaturaleza_ID.Caption)
        TConsulta.ID = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.Valor = Trim(LblNaturaleza_ID.Caption)
        TConsulta.Tabla = TblNaturaleza
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblNaturaleza_ID.Tag = TConsulta.ID
            LblNaturaleza_ID.Caption = "" & TConsulta.Valor
            LblNaturaleza_ID.ToolTipText = TConsulta.Valor
        End If
        LblProceso_ID.Tag = ""
        LblProceso_ID.Caption = ""
        LblProceso_ID.ToolTipText = ""
    Else
        LblNaturaleza_ID.Caption = ""
        LblNaturaleza_ID.ToolTipText = ""
        LblNaturaleza_ID.Tag = ""
        LblProceso_ID.Tag = ""
        LblProceso_ID.Caption = ""
        LblProceso_ID.ToolTipText = ""
    End If
    
End Sub

Private Sub LblProvincia_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    
    If Button = 1 Then
        If Val(Trim(LblRegion_ID.Tag)) = 0 Then Exit Sub
        TConsulta.IDDefecto = Val(Trim(LblProvincia_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblProvincia_ID.Caption)
        TConsulta.ID = Val(Trim(LblRegion_ID.Tag))
        TConsulta.Valor = Val(Trim(LblRegion_ID.Caption))
        TConsulta.Tabla = TblProvincia
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblProvincia_ID.Tag = TConsulta.ID
            LblProvincia_ID.Caption = "" & TConsulta.Valor
            LblProvincia_ID.ToolTipText = "" & TConsulta.Valor
            LblDistrito_ID.Caption = ""
            LblDistrito_ID.ToolTipText = ""
            LblDistrito_ID.Tag = ""
        End If
    ElseIf Button = 2 Then
        LblProvincia_ID.Tag = 0
        LblProvincia_ID.Caption = ""
        LblProvincia_ID.ToolTipText = ""
        LblDistrito_ID.Tag = 0
        LblDistrito_ID.Caption = ""
        LblDistrito_ID.ToolTipText = ""
    End If
    
End Sub

Private Sub LblRegion_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    
    If Button = 1 Then
        TConsulta.IDDefecto = Val(Trim(LblRegion_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblRegion_ID.Caption)
        TConsulta.ID = Val(Trim(LblRegion_ID.Tag))
        TConsulta.Tabla = TblRegion
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblRegion_ID.Tag = TConsulta.ID
            LblRegion_ID.Caption = "" & TConsulta.Valor
            LblRegion_ID.ToolTipText = "" & TConsulta.Valor
            LblProvincia_ID.Tag = ""
            LblProvincia_ID.Caption = ""
            LblProvincia_ID.ToolTipText = ""
            LblDistrito_ID.Caption = ""
            LblDistrito_ID.Tag = ""
            LblDistrito_ID.ToolTipText = ""
        End If
    ElseIf Button = 2 Then
        LblRegion_ID.Tag = 0
        LblRegion_ID.Caption = ""
        LblRegion_ID.ToolTipText = ""
        LblProvincia_ID.Tag = 0
        LblProvincia_ID.Caption = ""
        LblProvincia_ID.ToolTipText = ""
        LblDistrito_ID.Tag = 0
        LblDistrito_ID.Caption = ""
        LblDistrito_ID.ToolTipText = ""
    End If
    
End Sub

Private Sub LblProceso_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    If Button = 1 Then
        If Val(Trim(LblNaturaleza_ID.Tag)) = 0 Then Exit Sub
        TConsulta.IDDefecto = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.ValorDefecto = Trim(LblProceso_ID.Caption)
        
        TConsulta.ID = Val(Trim(LblNaturaleza_ID.Tag))
        TConsulta.Valor = Trim(LblProceso_ID.Caption)
        TConsulta.Tabla = TblProceso
        FrmEscojer.Show vbModal
        If TConsulta.Pin = True Then
            LblProceso_ID.Tag = TConsulta.ID
            LblProceso_ID.Caption = TConsulta.Valor
            LblProceso_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblProceso_ID.Caption = ""
        LblProceso_ID.Tag = ""
        LblProceso_ID.ToolTipText = ""
    End If
End Sub

Private Sub LblSala_ID_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
    
    If Button = 1 Then
        TConsulta.Tabla = TblSala
        FrmClase.Show vbModal
        If TConsulta.Pin = True Then
            LblSala_ID.Tag = TConsulta.ID
            LblSala_ID.Caption = TConsulta.Valor
            LblSala_ID.ToolTipText = TConsulta.Valor
        End If
    Else
        LblSala_ID.Tag = ""
        LblSala_ID.ToolTipText = ""
        LblSala_ID.Caption = ""
    End If
    
End Sub

Private Sub TxtLegajo_KeyPress(KeyAscii As Integer)
    KeyAscii = ObjFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtMonto_KeyPress(KeyAscii As Integer)
    KeyAscii = ObjFunciones.Numeros(KeyAscii)
End Sub


