VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmConsulta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta"
   ClientHeight    =   8370
   ClientLeft      =   3045
   ClientTop       =   3330
   ClientWidth     =   12735
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmBrowser.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8370
   ScaleWidth      =   12735
   StartUpPosition =   2  'CenterScreen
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
      TabIndex        =   31
      Tag             =   "Dato"
      Top             =   225
      Width           =   560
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
      TabIndex        =   30
      Tag             =   "Dato"
      Top             =   225
      Width           =   1470
   End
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
      TabIndex        =   29
      Tag             =   "Dato"
      Top             =   45
      Width           =   1620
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
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   1440
      Width           =   2900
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
      TabIndex        =   14
      Tag             =   "Dato"
      Top             =   1440
      Width           =   2900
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
      TabIndex        =   13
      Tag             =   "Dato"
      Top             =   1440
      Width           =   2900
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   3765
      Left            =   75
      TabIndex        =   9
      Top             =   4365
      Width           =   12540
      _ExtentX        =   22119
      _ExtentY        =   6641
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   53
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
   Begin VB.TextBox TxtDetalle 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   75
      MaxLength       =   8000
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   3465
      Width           =   2490
   End
   Begin VB.TextBox TxtCodigo 
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   4770
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   3735
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.TextBox TxtLegajoBusca 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   855
      MaxLength       =   4
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   0
      Width           =   570
   End
   Begin VB.Frame FraVista 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   75
      Left            =   4425
      TabIndex        =   3
      Top             =   5415
      Width           =   255
   End
   Begin VB.CheckBox ChkFecha 
      Caption         =   "Ingreso"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   2625
      TabIndex        =   1
      Top             =   3240
      Width           =   1035
   End
   Begin MSComCtl2.DTPicker TxtFecha 
      Height          =   360
      Index           =   0
      Left            =   2625
      TabIndex        =   0
      Top             =   3540
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   635
      _Version        =   393216
      Enabled         =   0   'False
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
   Begin MSComCtl2.DTPicker TxtFecha 
      Height          =   360
      Index           =   1
      Left            =   2625
      TabIndex        =   2
      Top             =   3990
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   635
      _Version        =   393216
      Enabled         =   0   'False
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
   Begin MSComctlLib.StatusBar StbEstado 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   10
      Top             =   8115
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   14755
            MinWidth        =   9701
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   2
            AutoSize        =   1
            Object.Width           =   7594
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   5100
      TabIndex        =   12
      Top             =   3315
      Width           =   7590
      _ExtentX        =   13388
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Buscar"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "seleccion"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporte"
            Object.ToolTipText     =   "Reporte"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "excel"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "word"
            Object.Tag             =   "reporte"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Enabled         =   0   'False
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin SIPROCURA.cCbo cboExpediente 
      Height          =   330
      Left            =   1485
      TabIndex        =   32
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
      TabIndex        =   33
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
      Format          =   20643843
      UpDown          =   -1  'True
      CurrentDate     =   37886
   End
   Begin SIPROCURA.cCbo cboProvincia 
      Height          =   375
      Left            =   1890
      TabIndex        =   34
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
      TabIndex        =   35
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
      TabIndex        =   36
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
      TabIndex        =   37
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
      TabIndex        =   38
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
      TabIndex        =   48
      Tag             =   "No"
      Top             =   585
      Width           =   555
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
      TabIndex        =   47
      Tag             =   "No"
      Top             =   585
      Width           =   705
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
      TabIndex        =   46
      Tag             =   "No"
      Top             =   585
      Width           =   570
   End
   Begin VB.Label Label7 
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
      TabIndex        =   45
      Top             =   0
      Width           =   540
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
      TabIndex        =   44
      Top             =   0
      Width           =   840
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
      TabIndex        =   43
      Top             =   0
      Width           =   690
   End
   Begin VB.Label Label1 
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
      TabIndex        =   42
      Top             =   0
      Width           =   1020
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
      TabIndex        =   41
      Top             =   585
      Width           =   585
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
      TabIndex        =   40
      Tag             =   "Dato"
      Top             =   585
      Width           =   4065
   End
   Begin VB.Label Label16 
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
      TabIndex        =   39
      Top             =   0
      Width           =   1455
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
      TabIndex        =   28
      Top             =   2160
      Width           =   315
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
      TabIndex        =   27
      Tag             =   "Dato"
      Top             =   2430
      Width           =   2895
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
      TabIndex        =   26
      Tag             =   "Dato"
      Top             =   1440
      Width           =   2895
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
      TabIndex        =   25
      Top             =   1170
      Width           =   525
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
      TabIndex        =   24
      Top             =   1170
      Width           =   1080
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
      TabIndex        =   23
      Top             =   1170
      Width           =   2115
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
      TabIndex        =   22
      Top             =   2160
      Width           =   555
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
      TabIndex        =   21
      Tag             =   "0"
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
      TabIndex        =   20
      Top             =   2160
      Width           =   660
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
      TabIndex        =   19
      Tag             =   "Dato"
      Top             =   2415
      Width           =   2895
   End
   Begin VB.Label Label3 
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
      TabIndex        =   18
      Top             =   1170
      Width           =   2265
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
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   2430
      Width           =   2895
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
      TabIndex        =   16
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label LblConsulta 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1950
      TabIndex        =   11
      Tag             =   "No"
      Top             =   3165
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   105
      TabIndex        =   8
      Top             =   3240
      Width           =   600
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H00808080&
      BackStyle       =   0  'Transparent
      Caption         =   "al"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   4350
      TabIndex        =   4
      Top             =   3615
      Width           =   165
   End
   Begin VB.Menu Menu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "Mensaje"
      End
   End
   Begin VB.Menu MnuEstadistica 
      Caption         =   "Estadistica"
      Visible         =   0   'False
      Begin VB.Menu MnuEstadisticaDia 
         Caption         =   "Estadistica por dia"
      End
      Begin VB.Menu MnuEstadisticaMes 
         Caption         =   "Estadistica por mes"
      End
   End
End
Attribute VB_Name = "FrmConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1
Private ObjFunciones As ClsFunciones
Private Rs As ADODB.Recordset
Dim sCriterio As String

Private Sub cboNaturaleza_Click()
    cboProceso.Borrar
    cboProceso.ID1 = cboNaturaleza.Codigo
    cboProceso.EjecutaConsulta (comboProceso)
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
        End If
    End Select
    
End Sub
Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    Dim ObjReporte As New ClsReporte
    Select Case Button.Key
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
        
    Case "busca":
        
        Dim ObjExpediente As New ClsExpediente, varCriterio As String, varLegajoFinal As Integer, varFechaInicial As String, varFechaFinal As String
        If ChkFecha.Value = 1 Then
            'Call ObjFunciones.Espera(1)
            If Not IsNull(TxtFecha(0).Value) Then varFechaInicial = TxtFecha(0).Value
            'Call ObjFunciones.Espera(1)
            If Not IsNull(TxtFecha(1).Value) Then varFechaFinal = TxtFecha(1).Value
        End If
        
        
        varCriterio = ObjExpediente.CriterioExpediente(TxtExpediente.Text, _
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
        Val(cboDistrito.Codigo), _
        Val(Trim(TxtLegajoBusca.Text)), _
        varFechaInicial, _
        varFechaFinal _
        )
        
        Set ObjExpediente = Nothing
        Call MuestraExpediente(varCriterio)
        LblConsulta.Caption = varCriterio
        Call ObjFunciones.ActualizaObjeto(Me, True, True)
        TxtFecha(0).Value = Now
        TxtFecha(1).Value = Now
        TxtAño.Value = Date
    Case "reporte":
        If Rs.State = adStateClosed Then Exit Sub
        If Rs.RecordCount = 0 Then Exit Sub
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.Reporte(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.Reporte(LblConsulta.Caption)
        End If
    Case "word":
        If Rs.State = adStateClosed Then Exit Sub
        If Rs.RecordCount = 0 Then Exit Sub
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.ReporteWord(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteWord(LblConsulta.Caption)
        End If
    Case "excel":
        If Rs.State = adStateClosed Then Exit Sub
        If Rs.RecordCount = 0 Then Exit Sub
        If Barra.Buttons("seleccion").Image = "s1" Then
            Call ObjReporte.ReporteExcel(" AND Expediente.codigo = '" & 0 & Rs!Codigo & "'")
        ElseIf Barra.Buttons("seleccion").Image = "s2" Then
            Call ObjReporte.ReporteExcel(LblConsulta.Caption)
        End If
    Case "sale"
        Unload Me
        Set FrmConsulta = Nothing
    End Select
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

Private Sub ChkFecha_Click()
    TxtFecha(0).Enabled = ChkFecha.Value
    TxtFecha(1).Enabled = ChkFecha.Value
End Sub
Private Sub Form_Activate()
    If TxtExpediente.Visible = True Then TxtExpediente.SetFocus
    FraVista.Move 0, 0, 0, 0
End Sub

Private Sub Form_Deactivate()
    FraVista.ZOrder
    FraVista.Move 0, 0, 17000, 17000
End Sub

Private Sub Form_Initialize()
    DataGrid1.Splits(0).Size = 87
    DataGrid1.Splits(0).AllowSizing = False
    DataGrid1.Splits(0).SizeMode = dbgExact
End Sub

Private Sub Form_Load()
    
    Set ObjFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
    
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("busca").Image = "busquita"
    Barra.Buttons("excel").Image = "excel"
    Barra.Buttons("word").Image = "word"
    Barra.Buttons("reporte").Image = "reporte"
    Barra.Buttons("seleccion").Image = "s1"
    Barra.Buttons("sale").Image = "sale"
    Call ObjFunciones.ActualizaObjeto(Me, True, True)
    TxtFecha(0).Value = Now
    TxtFecha(1).Value = Now
    TxtAño.Value = Date
    
    cboExpediente.EjecutaConsulta comboExpediente
    cboNaturaleza.EjecutaConsulta comboNaturaleza
    cboRegion.EjecutaConsulta comboRegion
    
    
End Sub



Private Sub BotonesGrabar(Estado As Boolean)
    'Barra.Buttons("graba").Enabled = Estado
    'Barra.Buttons("cancela").Enabled = Estado
End Sub
Public Sub BotonesMantenimiento(Estado As Boolean)
    
    'Barra.Buttons("edita").Enabled = Estado
    'Barra.Buttons("elimina").Enabled = Estado
    Barra.Buttons("reporte").Enabled = Estado
    Barra.Buttons("excel").Enabled = Estado
    Barra.Buttons("word").Enabled = Estado
    Barra.Buttons("seleccion").Enabled = Estado
    
End Sub

Private Sub LblEstado_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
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

Private Sub LblFiscalia_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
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

Private Sub LblJuzgado_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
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

Private Sub LblMateria_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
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








Private Sub LblSala_ID_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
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

Private Sub MuestraExpediente(Optional varCriterio As String = "")
    Dim ObjExpediente As New ClsExpediente
    Set Rs = ObjExpediente.MuestraExpedientes(varCriterio)
    Set DataGrid1.DataSource = Rs
    StbEstado.Panels(2).Text = ObjExpediente.CantidadEncontrada(varCriterio) & " registro(s)"
    Set ObjExpediente = Nothing
    
    With DataGrid1.Splits(0)
        
        .Columns(0).Width = 0
        
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        
        .Columns(3).Caption = "Tipo"
        .Columns(3).Width = 1650
        .Columns(3).WrapText = True
        
        
        
        .Columns(4).Caption = "Legajo"
        .Columns(4).Width = 1200
        .Columns(4).WrapText = True
        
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
        .Columns(29).Width = 0
        .Columns(30).Width = 0
        .Columns(31).Width = 0
        .Columns(32).Width = 0
        .Columns(33).Width = 0
        
        
    End With
    
    With DataGrid1.Splits(1)
        .Columns(0).Width = 0
        .Columns(1).Width = 0
        .Columns(2).Width = 0
        .Columns(3).Width = 0
        .Columns(4).Width = 0
        
        
        .Columns(5).Caption = "Expediente"
        .Columns(5).Width = 1200
        
        .Columns(6).Caption = "Naturaleza"
        .Columns(6).Width = 1500
        .Columns(6).WrapText = True
        
        
        .Columns(7).Caption = "Proceso"
        .Columns(7).Width = 1500
        .Columns(7).WrapText = True
        
        .Columns(8).Caption = "Materia"
        .Columns(8).Width = 2000
        .Columns(8).WrapText = True
        
        .Columns(9).Caption = "Demandante"
        .Columns(9).Width = 2000
        .Columns(9).WrapText = True
        
        
        .Columns(10).Caption = "Demandado"
        .Columns(10).Width = 2000
        .Columns(10).WrapText = True
        
        .Columns(11).Caption = "Parte Civil"
        .Columns(11).Width = 3000
        .Columns(11).WrapText = True
        
        .Columns(12).Caption = "Juzgado"
        .Columns(12).Width = 2000
        .Columns(12).WrapText = True
        
        .Columns(13).Caption = "Fiscalia"
        .Columns(13).Width = 2000
        .Columns(13).WrapText = True
        
        .Columns(14).Caption = "Sala"
        .Columns(14).Width = 2000
        .Columns(14).WrapText = True
        
        .Columns(15).Caption = "Región"
        .Columns(15).Width = 1500
        .Columns(16).Caption = "Provincia"
        .Columns(16).Width = 2000
        .Columns(17).Caption = "Distrito"
        .Columns(17).Width = 2200
        
        .Columns(18).Caption = "Detalle"
        .Columns(18).Width = 6000
        .Columns(18).WrapText = True
        
        .Columns(19).Caption = "Estado"
        .Columns(19).Width = 1500
        .Columns(19).WrapText = True
        
        .Columns(20).Caption = "Monto"
        .Columns(20).Width = 1000
        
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
End Sub


Private Sub TxtLegajo_KeyPress(KeyAscii As Integer)
    KeyAscii = ObjFunciones.Numeros(KeyAscii)
End Sub
