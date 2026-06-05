VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmBusca 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Busca"
   ClientHeight    =   8565
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11190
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
   Icon            =   "FrmBuscaDocumento.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8565
   ScaleWidth      =   11190
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox TxtNumero 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4095
      MaxLength       =   30
      TabIndex        =   33
      Tag             =   "Dato"
      Top             =   1695
      Width           =   2325
   End
   Begin VB.TextBox TxtEscritoNumero 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   3
      TabIndex        =   32
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va el numero del escrito"
      Top             =   1695
      Width           =   585
   End
   Begin VB.TextBox TxtEscritoLetra 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   720
      MaxLength       =   3
      TabIndex        =   31
      Tag             =   "Dato"
      ToolTipText     =   "Aqui va la letra del escrito"
      Top             =   1695
      Width           =   435
   End
   Begin VB.TextBox TxtLE 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   4650
      MaxLength       =   8
      TabIndex        =   30
      Tag             =   "Dato"
      Top             =   2325
      Width           =   1065
   End
   Begin VB.TextBox TxtCargo 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      MaxLength       =   100
      TabIndex        =   29
      Tag             =   "Dato"
      Top             =   2325
      Width           =   3675
   End
   Begin VB.TextBox TxtDireccion 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   550
      Left            =   6470
      MaxLength       =   200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   28
      Tag             =   "Dato"
      Top             =   1495
      Width           =   4650
   End
   Begin VB.TextBox TxtRecurrente 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   200
      TabIndex        =   27
      Tag             =   "Dato"
      Top             =   2325
      Width           =   4515
   End
   Begin VB.TextBox TxtExpediente 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   3225
      MaxLength       =   4
      TabIndex        =   26
      Tag             =   "Daton"
      Top             =   375
      Width           =   885
   End
   Begin VB.TextBox TxtAsunto 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   705
      Left            =   75
      MaxLength       =   650
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   25
      Tag             =   "Dato"
      Top             =   2955
      Width           =   4515
   End
   Begin VB.CheckBox chkFax 
      BackColor       =   &H00404040&
      Caption         =   "Fax"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   975
      Width           =   765
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   390
      Left            =   1725
      TabIndex        =   20
      Top             =   5025
      Width           =   2865
      Begin VB.OptionButton optFecha 
         BackColor       =   &H00000000&
         Caption         =   "EXPEDIENTE"
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   1
         Left            =   1275
         TabIndex        =   22
         Top             =   75
         Width           =   1740
      End
      Begin VB.OptionButton optFecha 
         BackColor       =   &H00000000&
         Caption         =   "ESCRITO"
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Index           =   0
         Left            =   0
         TabIndex        =   21
         Top             =   75
         Value           =   -1  'True
         Width           =   1365
      End
   End
   Begin Documento.cCbo cboResponsable 
      Height          =   390
      Left            =   4725
      TabIndex        =   19
      Tag             =   "Dato"
      Top             =   3225
      Width           =   3840
      _extentx        =   6773
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":000C
      fuente          =   "FrmBuscaDocumento.frx":0034
   End
   Begin Documento.cCbo cboEstado 
      Height          =   390
      Left            =   8625
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   3225
      Width           =   2415
      _extentx        =   4260
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":005C
      fuente          =   "FrmBuscaDocumento.frx":0084
   End
   Begin VB.OptionButton OptConsulta 
      BackColor       =   &H00000000&
      Caption         =   "Estadistica 3"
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
      Index           =   3
      Left            =   2625
      TabIndex        =   17
      Top             =   7500
      Width           =   1515
   End
   Begin VB.OptionButton OptConsulta 
      BackColor       =   &H00000000&
      Caption         =   "Estadistica 3"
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
      Index           =   2
      Left            =   2625
      TabIndex        =   16
      Top             =   7275
      Width           =   1515
   End
   Begin VB.OptionButton OptConsulta 
      BackColor       =   &H00000000&
      Caption         =   "Estadistica 2"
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
      Index           =   1
      Left            =   2625
      TabIndex        =   15
      Top             =   6975
      Width           =   1515
   End
   Begin VB.CommandButton CmdExcel 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "&Estadistic"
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
      Left            =   7875
      Picture         =   "FrmBuscaDocumento.frx":00AC
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Imprimir Estadistica"
      Top             =   6600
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
      Left            =   7050
      Picture         =   "FrmBuscaDocumento.frx":1D76
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir Expediente"
      Top             =   6600
      Width           =   800
   End
   Begin VB.OptionButton OptConsulta 
      BackColor       =   &H00000000&
      Caption         =   "Estadistica 1"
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
      Index           =   0
      Left            =   2625
      TabIndex        =   12
      Top             =   6750
      Width           =   1515
   End
   Begin VB.TextBox txtUbicacion 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   75
      MaxLength       =   100
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   4500
      Width           =   1890
   End
   Begin VB.CommandButton CmdBuscaUbicacion 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   1500
      Picture         =   "FrmBuscaDocumento.frx":3A40
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Buscar"
      Top             =   3900
      Width           =   480
   End
   Begin VB.CommandButton CmdBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "Buscar"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   9375
      Picture         =   "FrmBuscaDocumento.frx":41AA
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Seleccionar Ubicacion"
      Top             =   5025
      Width           =   800
   End
   Begin VB.OptionButton OptUbicacion 
      BackColor       =   &H00000000&
      Caption         =   "DISTRITO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   4
      Top             =   4125
      Value           =   -1  'True
      Width           =   1290
   End
   Begin VB.OptionButton OptUbicacion 
      BackColor       =   &H00000000&
      Caption         =   "PROVINCIA"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   3
      Top             =   3825
      Width           =   1440
   End
   Begin VB.CommandButton CmdBorra 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "Borra"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   10275
      Picture         =   "FrmBuscaDocumento.frx":5E74
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Buscar"
      Top             =   2100
      Width           =   800
   End
   Begin VB.CheckBox ChkFecha 
      BackColor       =   &H00000000&
      Caption         =   "IINGRESO EL"
      BeginProperty Font 
         Name            =   "Verdana"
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
      TabIndex        =   1
      Top             =   5100
      Width           =   1740
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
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
      Left            =   10275
      Picture         =   "FrmBuscaDocumento.frx":7B3E
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir del Formulario"
      Top             =   5025
      Width           =   800
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   1140
      Left            =   2025
      TabIndex        =   8
      Top             =   3825
      Width           =   9090
      _ExtentX        =   16034
      _ExtentY        =   2011
      _Version        =   393216
      BackColor       =   0
      ForeColor       =   16777215
      HeadLines       =   1
      RowHeight       =   19
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSComCtl2.DTPicker TxtFecha1 
      Height          =   360
      Left            =   5175
      TabIndex        =   9
      Top             =   5100
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   635
      _Version        =   393216
      Enabled         =   0   'False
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
      CustomFormat    =   "dddd dd MMMM 'de' yyyy"
      Format          =   51314689
      CurrentDate     =   37180
   End
   Begin MSComCtl2.DTPicker TxtFecha2 
      Height          =   360
      Left            =   7050
      TabIndex        =   10
      Top             =   5100
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   635
      _Version        =   393216
      Enabled         =   0   'False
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
      CustomFormat    =   "dddd dd MMMM 'de' yyyy"
      Format          =   51314689
      CurrentDate     =   37180
   End
   Begin Documento.cCbo cboExpediente 
      Height          =   390
      Left            =   75
      TabIndex        =   24
      Tag             =   "Daton"
      Top             =   375
      Width           =   3090
      _extentx        =   5450
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":9808
      fuente          =   "FrmBuscaDocumento.frx":9830
   End
   Begin MSComCtl2.DTPicker TxtAno 
      Height          =   360
      Left            =   4125
      TabIndex        =   34
      Tag             =   "Daton"
      Top             =   375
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
      Format          =   51314691
      UpDown          =   -1  'True
      CurrentDate     =   37180
      MinDate         =   -108750
   End
   Begin Documento.cCbo cboMateria 
      Height          =   390
      Left            =   5025
      TabIndex        =   35
      Tag             =   "Daton"
      Top             =   375
      Width           =   3015
      _extentx        =   4128
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":9858
      fuente          =   "FrmBuscaDocumento.frx":9880
   End
   Begin Documento.cCbo cboRegion 
      Height          =   390
      Left            =   3225
      TabIndex        =   36
      Tag             =   "Daton"
      Top             =   990
      Width           =   2190
      _extentx        =   3863
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":98A8
      fuente          =   "FrmBuscaDocumento.frx":98D0
   End
   Begin Documento.cCbo cboProvincia 
      Height          =   390
      Left            =   5475
      TabIndex        =   37
      Tag             =   "Daton"
      Top             =   990
      Width           =   2565
      _extentx        =   4128
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":98F8
      fuente          =   "FrmBuscaDocumento.frx":9920
   End
   Begin Documento.cCbo cboDistrito 
      Height          =   390
      Left            =   8100
      TabIndex        =   38
      Tag             =   "Daton"
      Top             =   990
      Width           =   3015
      _extentx        =   5318
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":9948
      fuente          =   "FrmBuscaDocumento.frx":9970
   End
   Begin Documento.cCbo cboDocumento 
      Height          =   390
      Left            =   1950
      TabIndex        =   39
      Tag             =   "Dato"
      Top             =   1695
      Width           =   2115
      _extentx        =   3731
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":9998
      fuente          =   "FrmBuscaDocumento.frx":99C0
   End
   Begin Documento.cCbo cboSubMateria 
      Height          =   390
      Left            =   8100
      TabIndex        =   56
      Tag             =   "Daton"
      Top             =   375
      Width           =   3000
      _extentx        =   5292
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":99E8
      fuente          =   "FrmBuscaDocumento.frx":9A10
   End
   Begin Documento.cCbo cboProcedencia 
      Height          =   390
      Left            =   5025
      TabIndex        =   57
      Tag             =   "Daton"
      Top             =   375
      Width           =   6015
      _extentx        =   10610
      _extenty        =   688
      fuente          =   "FrmBuscaDocumento.frx":9A38
      fuente          =   "FrmBuscaDocumento.frx":9A60
   End
   Begin VB.Label lblSubMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&SUB MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8100
      TabIndex        =   59
      Top             =   75
      Width           =   1350
   End
   Begin VB.Label lblProcedencia 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&PROCEDENCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5025
      TabIndex        =   58
      Top             =   75
      Width           =   1380
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "DEL"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4725
      TabIndex        =   55
      Top             =   5100
      Width           =   360
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RESPONSABLE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4725
      TabIndex        =   54
      Tag             =   "No"
      Top             =   2925
      Width           =   1395
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ESTADO"
      ForeColor       =   &H00E0E0E0&
      Height          =   240
      Left            =   8625
      TabIndex        =   53
      Tag             =   "No"
      Top             =   2925
      Width           =   810
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00400000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00FFFFFF&
      Height          =   840
      Left            =   4650
      Top             =   2850
      Width           =   6495
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&TIPO EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   90
      TabIndex        =   52
      Tag             =   "No"
      Top             =   75
      Width           =   1770
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TIPO DOCUMENTO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1950
      TabIndex        =   51
      Tag             =   "No"
      Top             =   1440
      Width           =   1815
   End
   Begin VB.Label LblEscrito 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&ESCRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   50
      Tag             =   "No"
      Top             =   1440
      Width           =   870
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "C&ARGO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5775
      TabIndex        =   49
      Tag             =   "No"
      Top             =   2070
      Width           =   675
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "D.N.I."
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4650
      TabIndex        =   48
      Tag             =   "No"
      Top             =   2070
      Width           =   570
   End
   Begin VB.Label Recurrenter 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RECURRENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   47
      Tag             =   "No"
      Top             =   2070
      Width           =   1260
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&ASUNTO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   46
      Tag             =   "No"
      Top             =   2700
      Width           =   825
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&REGION"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3225
      TabIndex        =   45
      Tag             =   "No"
      Top             =   735
      Width           =   735
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&DISTRITO"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8100
      TabIndex        =   44
      Tag             =   "No"
      Top             =   735
      Width           =   960
   End
   Begin VB.Label LblExpediente 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "EXPEDIENTE"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3225
      TabIndex        =   43
      Tag             =   "No"
      Top             =   75
      Width           =   1215
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "D&IRECCIÓN"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5250
      TabIndex        =   42
      Tag             =   "No"
      Top             =   1440
      Width           =   1080
   End
   Begin VB.Label lblMateria 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "&MATERIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5025
      TabIndex        =   41
      Top             =   75
      Width           =   885
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&PROVINCIA"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5475
      TabIndex        =   40
      Tag             =   "No"
      Top             =   735
      Width           =   1080
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "AL"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   6750
      TabIndex        =   11
      Top             =   5100
      Width           =   240
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000005&
      FillColor       =   &H00404040&
      Height          =   1440
      Left            =   -75
      Top             =   0
      Width           =   12000
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensjae"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
   Begin VB.Menu MnuOpciones1 
      Caption         =   "Opciones1"
      Visible         =   0   'False
      Begin VB.Menu MnuImportarExcel1 
         Caption         =   "Importar a Excel"
      End
      Begin VB.Menu MnuImportarWord1 
         Caption         =   "Importar a Word"
      End
      Begin VB.Menu MnuHistoriaExpediente1 
         Caption         =   "Historia del Expediente"
      End
   End
   Begin VB.Menu MnuOpciones2 
      Caption         =   "Opciones2"
      Visible         =   0   'False
      Begin VB.Menu MnuImportarExcel2 
         Caption         =   "Importar a Excel"
      End
      Begin VB.Menu MnuImportarWord2 
         Caption         =   "Importar a Word"
      End
   End
End
Attribute VB_Name = "FrmBusca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Enum ETipoConsulta_
    ConsultaConBandeja
    ConsultaSinBandeja
End Enum
Public TipoConsulta As ETipoConsulta_

Private m_EventsHandler As CEventsHandler  'Manejador de eventos
Dim objFunciones As ClsFunciones
Private bolTermino As Boolean

Public Property Set EventsHandler(v As CEventsHandler) 'Manejador de eventos
    Set m_EventsHandler = v
End Property

Private Sub cboExpediente_Click()
    If bolTermino = False Then Exit Sub
    DatosAver cboExpediente.Dato1
End Sub

Private Sub cboMateria_Click()
    If bolTermino = False Then Exit Sub
    cboSubMateria.ID1 = cboMateria.Codigo
    cboSubMateria.EjecutaConsulta (comboSubMateria)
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

Private Sub ChkFecha_Click()
    TxtFecha1.Enabled = CBool(ChkFecha.Value)
    TxtFecha2.Enabled = CBool(ChkFecha.Value)
    optFecha(0).Enabled = CBool(ChkFecha.Value)
    optFecha(1).Enabled = CBool(ChkFecha.Value)
End Sub

Private Sub CmdBorra_Click()
    objFunciones.ActualizaObjeto Me, True, True
End Sub

Private Sub CmdBuscar_Click()

    Dim objDocumento As clsDocumento, vrtCriterio  As Variant
    Set objDocumento = New clsDocumento
    
    vrtCriterio = objDocumento.Criterio(CBool(ChkFecha.Value), _
    IIf(optFecha(0).Value = True, 0, 1), _
    Format(TxtFecha1.Value, "dd/MM/yyyy"), _
    Format(TxtFecha2.Value + 1, "dd/MM/yyyy"), _
    Val(cboExpediente.Codigo), _
    Val(TxtExpediente.Text), Year(TxtAno.Value), Val(cboProcedencia.Codigo), _
    Val(cboMateria.Codigo), Val(cboRegion.Codigo), Val(cboProvincia.Codigo), _
    Val(cboDistrito.Codigo), Val(cboDocumento.Codigo), Trim$(TxtNumero.Text), _
    Trim$(TxtRecurrente.Text), Trim$(TxtLE.Text), Trim$(TxtCargo.Text), _
    Val(TxtEscritoNumero.Text), Trim$(TxtEscritoLetra.Text), Trim$(TxtAsunto.Text), _
    Val(cboResponsable.Codigo), Val(cboEstado.Codigo))
    
    If Trim$(vrtCriterio(0)) = "Nancy" Then Exit Sub
    
    '0 Expediente
    '1 Escrito
    
    Dim arrArgumentos
    arrArgumentos = Array(vrtCriterio(0), vrtCriterio(1))
    
    If TipoConsulta = ConsultaConBandeja Then
        m_EventsHandler.Trigger Nothing, "Busca", arrArgumentos
    ElseIf TipoConsulta = ConsultaSinBandeja Then
        Dim frmBandeja2 As frmBandeja2
        Set frmBandeja2 = New frmBandeja2
        frmBandeja2.MuestraExpediente Trim$(vrtCriterio(0)), Trim$(vrtCriterio(1))
        Unload Me
        Set FrmBusca = Nothing
        frmBandeja2.Show vbModal
    End If
    
    Unload Me
    Set FrmBusca = Nothing
    
End Sub

Private Sub CmdBuscaUbicacion_Click()
    Dim objUbigeo As clsUbigeo
    Set objUbigeo = New clsUbigeo
    If OptUbicacion(0).Value = True Then
        objUbigeo.Ubigeo Provincia, Trim$(txtUbicacion.Text), DataGrid1
    ElseIf OptUbicacion(1).Value = True Then
        objUbigeo.Ubigeo Distrito, Trim$(txtUbicacion.Text), DataGrid1
    End If
    Set objUbigeo = Nothing
End Sub

Private Sub CmdImprime_Click()
    'If PBusca = False Then Exit Sub
    Call BasConsulta.PReporteExpediente("")
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    Set FrmBusca = Nothing
End Sub

Private Sub DataGrid1_ButtonClick(ByVal ColIndex As Integer)
    cboRegion.Codigo = Val(DataGrid1.Columns(3).Value)
    cboProvincia.Codigo = Val(DataGrid1.Columns(4).Value)
    cboDistrito.Codigo = Val(DataGrid1.Columns(5).Value)
End Sub

Private Sub Form_Activate()
    If TxtExpediente.Visible = True Then TxtExpediente.SetFocus
    cboExpediente.Codigo = TDefecto.CodigoTipoExpediente
End Sub

Private Sub Form_Load()

    bolTermino = False
    Set objFunciones = New ClsFunciones
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario Me.hwnd
    
    TxtFecha1.Value = Date
    TxtFecha2.Value = Date
    TxtAno.Value = Date
    
    cboExpediente.EjecutaConsulta (comboExpediente)
    cboMateria.EjecutaConsulta (comboMateria)
    cboMateria.Ancho 300
    cboRegion.EjecutaConsulta (comboRegion)
    cboProvincia.ID1 = 0
    cboProvincia.EjecutaConsulta (comboProvincia)
    cboDistrito.ID1 = 0
    cboDistrito.EjecutaConsulta (comboDistrito)
    
    cboDocumento.EjecutaConsulta (comboDocumento)
    cboDocumento.Ancho 250
    
    cboProcedencia.EjecutaConsulta (comboProcedencia)
    cboProcedencia.Ancho 350

    cboEstado.EjecutaConsulta (comboEstado)
    cboEstado.Ancho 250
    
    cboResponsable.EjecutaConsulta (comboUsuarioResponsable)
    cboResponsable.Ancho 350
    
    bolTermino = True
    
End Sub


Private Sub PVer()
    ' If Rs1.State = adStateClosed Then Exit Sub
    ' If Rs1.RecordCount = 0 Then Exit Sub
    '
    ' Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & 0 & Rs1!Codigo & "' ")
    ' If TConsulta.Criterio = "Nuevo" Then Unload Me: Exit Sub
    '
    ' TConsulta.Pin = False
    ' TConsulta.Criterio = "Busca"
    '
    ' FrmDocumento.Show vbModal
    '
    ' 'Si ha sido editado el documento?
    ' 'If TConsulta.Pin = True Then
    '
    ' 'End If
End Sub


Private Sub Form_Terminate()
    Set objFunciones = Nothing
End Sub

Private Sub OptUbicacion_Click(Index As Integer)
    txtUbicacion.SetFocus
End Sub

Private Sub TxtAsunto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtEscritoLetra_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtEscritoNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtEscritoNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtExpediente_KeyDown(KeyCode As Integer, Shift As Integer)
    If Me.Height < 4500 Then Exit Sub
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtExpediente_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub

Private Sub TxtUbicacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscaUbicacion_Click
    End If
End Sub

Private Sub DatosAver(strBoolean As String)
    If Trim(strBoolean) = "" Then Exit Sub
    
    LblExpediente.Visible = CBool(strBoolean)
    LblEscrito.Visible = CBool(strBoolean)
    TxtExpediente.Visible = CBool(strBoolean)
    TxtExpediente.Text = ""
    TxtAno.Visible = CBool(strBoolean)
    TxtEscritoNumero.Visible = CBool(strBoolean)
    TxtEscritoNumero.Text = ""
    TxtEscritoLetra.Visible = CBool(strBoolean)
    TxtEscritoLetra.Text = ""
    
    cboProcedencia.Visible = Not CBool(strBoolean)
    cboProcedencia.Codigo = 0
    lblProcedencia.Visible = Not CBool(strBoolean)
    
    lblMateria.Visible = CBool(strBoolean)
    lblSubMateria.Visible = CBool(strBoolean)
    cboMateria.Visible = CBool(strBoolean)
    cboMateria.Codigo = 0
    cboSubMateria.Visible = CBool(strBoolean)
    cboSubMateria.Codigo = 0
    
End Sub
