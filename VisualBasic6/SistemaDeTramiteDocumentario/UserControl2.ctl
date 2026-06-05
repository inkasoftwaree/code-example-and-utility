VERSION 5.00
Begin VB.UserControl cEscrito 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000004&
   ClientHeight    =   6105
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11565
   ControlContainer=   -1  'True
   DataBindingBehavior=   2  'vbComplexBound
   DataSourceBehavior=   1  'vbDataSource
   FillColor       =   &H8000000A&
   ForwardFocus    =   -1  'True
   ScaleHeight     =   6105
   ScaleWidth      =   11565
   Begin VB.TextBox TxtObservacion 
      BackColor       =   &H00000040&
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
      Height          =   1275
      Index           =   3
      Left            =   4050
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   42
      Top             =   4050
      Width           =   3915
   End
   Begin VB.TextBox txtGenerado 
      BackColor       =   &H00000000&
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
      Height          =   1275
      Index           =   3
      Left            =   7950
      Locked          =   -1  'True
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   41
      Top             =   4050
      Width           =   3540
   End
   Begin VB.TextBox TxtObservacion 
      BackColor       =   &H00000040&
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
      Height          =   1275
      Index           =   2
      Left            =   4050
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   30
      Top             =   2700
      Width           =   3915
   End
   Begin VB.TextBox txtGenerado 
      BackColor       =   &H00000000&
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
      Height          =   1275
      Index           =   2
      Left            =   7950
      Locked          =   -1  'True
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   29
      Top             =   2700
      Width           =   3540
   End
   Begin VB.TextBox TxtObservacion 
      BackColor       =   &H00000040&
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
      Height          =   1275
      Index           =   1
      Left            =   4050
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Top             =   1350
      Width           =   3915
   End
   Begin VB.TextBox txtGenerado 
      BackColor       =   &H00000000&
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
      Height          =   1275
      Index           =   1
      Left            =   7950
      Locked          =   -1  'True
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   17
      Top             =   1350
      Width           =   3540
   End
   Begin VB.CommandButton cmdNavega 
      Height          =   600
      Index           =   3
      Left            =   10815
      Picture         =   "UserControl2.ctx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5400
      Width           =   600
   End
   Begin VB.CommandButton cmdNavega 
      Height          =   600
      Index           =   2
      Left            =   10170
      Picture         =   "UserControl2.ctx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   5400
      Width           =   600
   End
   Begin VB.CommandButton cmdNavega 
      Height          =   600
      Index           =   1
      Left            =   9495
      Picture         =   "UserControl2.ctx":1994
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5400
      Width           =   600
   End
   Begin VB.CommandButton cmdNavega 
      Height          =   600
      Index           =   0
      Left            =   8820
      Picture         =   "UserControl2.ctx":265E
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   5400
      Width           =   600
   End
   Begin VB.TextBox txtGenerado 
      BackColor       =   &H00000000&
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
      Height          =   1275
      Index           =   0
      Left            =   7950
      Locked          =   -1  'True
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   0
      Width           =   3540
   End
   Begin VB.TextBox TxtObservacion 
      BackColor       =   &H00000040&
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
      Height          =   1275
      Index           =   0
      Left            =   4050
      MaxLength       =   550
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   0
      Width           =   3915
   End
   Begin VB.Label lblCodigoExpediente 
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   240
      Left            =   8250
      TabIndex        =   53
      Top             =   6000
      Width           =   540
   End
   Begin VB.Label lblFechaIngreso_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ingreso :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   3
      Left            =   75
      TabIndex        =   52
      Top             =   4320
      Width           =   975
   End
   Begin VB.Label lblDocumento_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Documento     :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   3
      Left            =   75
      TabIndex        =   51
      Top             =   4590
      Width           =   975
   End
   Begin VB.Label lblRecurrente_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente      :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   3
      Left            =   75
      TabIndex        =   50
      Top             =   4860
      Width           =   990
   End
   Begin VB.Label lblEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Escrito"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   270
      Index           =   3
      Left            =   75
      TabIndex        =   49
      Top             =   4050
      Width           =   765
   End
   Begin VB.Label lblEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   3
      Left            =   1200
      TabIndex        =   48
      ToolTipText     =   "Estado del Escrito"
      Top             =   4050
      Width           =   2640
   End
   Begin VB.Label lblFechaIngreso 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Ingreso"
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
      Index           =   3
      Left            =   1155
      TabIndex        =   47
      Top             =   4320
      Width           =   2850
   End
   Begin VB.Label lblDocumento 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Documento"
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
      Index           =   3
      Left            =   1155
      TabIndex        =   46
      Top             =   4590
      Width           =   2850
   End
   Begin VB.Label lblRecurrente 
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente"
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
      Height          =   465
      Index           =   3
      Left            =   1155
      TabIndex        =   45
      Top             =   4860
      Width           =   2850
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   3
      Left            =   3675
      TabIndex        =   44
      Top             =   4050
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Image imgVer 
      Height          =   240
      Index           =   3
      Left            =   900
      MouseIcon       =   "UserControl2.ctx":3328
      MousePointer    =   99  'Custom
      Picture         =   "UserControl2.ctx":3FF2
      Top             =   4125
      Width           =   240
   End
   Begin VB.Label lblIndex 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   3
      Left            =   3000
      TabIndex        =   43
      Top             =   4125
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label lblFechaIngreso_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ingreso :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   2
      Left            =   75
      TabIndex        =   40
      Top             =   2970
      Width           =   975
   End
   Begin VB.Label lblDocumento_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Documento     :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   2
      Left            =   75
      TabIndex        =   39
      Top             =   3240
      Width           =   975
   End
   Begin VB.Label lblRecurrente_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente      :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   2
      Left            =   75
      TabIndex        =   38
      Top             =   3510
      Width           =   990
   End
   Begin VB.Label lblEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Escrito"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   270
      Index           =   2
      Left            =   75
      TabIndex        =   37
      Top             =   2700
      Width           =   765
   End
   Begin VB.Label lblEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   2
      Left            =   1200
      TabIndex        =   36
      ToolTipText     =   "Estado del Escrito"
      Top             =   2700
      Width           =   2640
   End
   Begin VB.Label lblFechaIngreso 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Ingreso"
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
      Index           =   2
      Left            =   1155
      TabIndex        =   35
      Top             =   2970
      Width           =   2850
   End
   Begin VB.Label lblDocumento 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Documento"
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
      Index           =   2
      Left            =   1155
      TabIndex        =   34
      Top             =   3240
      Width           =   2850
   End
   Begin VB.Label lblRecurrente 
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente"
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
      Height          =   465
      Index           =   2
      Left            =   1155
      TabIndex        =   33
      Top             =   3510
      Width           =   2850
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   2
      Left            =   3675
      TabIndex        =   32
      Top             =   2700
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Image imgVer 
      Height          =   240
      Index           =   2
      Left            =   900
      MouseIcon       =   "UserControl2.ctx":437C
      MousePointer    =   99  'Custom
      Picture         =   "UserControl2.ctx":5046
      Top             =   2775
      Width           =   240
   End
   Begin VB.Label lblIndex 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   2
      Left            =   3000
      TabIndex        =   31
      Top             =   2775
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label lblFechaIngreso_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ingreso :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   28
      Top             =   1620
      Width           =   975
   End
   Begin VB.Label lblDocumento_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Documento     :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   27
      Top             =   1890
      Width           =   975
   End
   Begin VB.Label lblRecurrente_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente      :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   26
      Top             =   2160
      Width           =   990
   End
   Begin VB.Label lblEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Escrito"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   270
      Index           =   1
      Left            =   75
      TabIndex        =   25
      Top             =   1350
      Width           =   765
   End
   Begin VB.Label lblEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   1
      Left            =   1200
      TabIndex        =   24
      ToolTipText     =   "Estado del Escrito"
      Top             =   1350
      Width           =   2640
   End
   Begin VB.Label lblFechaIngreso 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Ingreso"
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
      Index           =   1
      Left            =   1155
      TabIndex        =   23
      Top             =   1620
      Width           =   2850
   End
   Begin VB.Label lblDocumento 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Documento"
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
      Index           =   1
      Left            =   1155
      TabIndex        =   22
      Top             =   1890
      Width           =   2850
   End
   Begin VB.Label lblRecurrente 
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente"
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
      Height          =   465
      Index           =   1
      Left            =   1155
      TabIndex        =   21
      Top             =   2160
      Width           =   2850
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   1
      Left            =   3675
      TabIndex        =   20
      Top             =   1350
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Image imgVer 
      Height          =   240
      Index           =   1
      Left            =   900
      MouseIcon       =   "UserControl2.ctx":53D0
      MousePointer    =   99  'Custom
      Picture         =   "UserControl2.ctx":609A
      Top             =   1425
      Width           =   240
   End
   Begin VB.Label lblIndex 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   1
      Left            =   3000
      TabIndex        =   19
      Top             =   1425
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label lblIndex 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   0
      Left            =   3000
      TabIndex        =   16
      Top             =   75
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label lblPagina 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   90
      TabIndex        =   15
      Top             =   5580
      Width           =   8505
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      Height          =   600
      Left            =   0
      Top             =   5400
      Width           =   8715
   End
   Begin VB.Image imgVer 
      Height          =   240
      Index           =   0
      Left            =   900
      MouseIcon       =   "UserControl2.ctx":6424
      MousePointer    =   99  'Custom
      Picture         =   "UserControl2.ctx":70EE
      Top             =   75
      Width           =   240
   End
   Begin VB.Label lblCodigo 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Index           =   0
      Left            =   3675
      TabIndex        =   10
      Top             =   0
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.Label lblRecurrente 
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente"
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
      Height          =   465
      Index           =   0
      Left            =   1155
      TabIndex        =   9
      Top             =   810
      Width           =   2850
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDocumento 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Documento"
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
      Index           =   0
      Left            =   1155
      TabIndex        =   8
      Top             =   540
      Width           =   2850
   End
   Begin VB.Label lblFechaIngreso 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Ingreso"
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
      Index           =   0
      Left            =   1155
      TabIndex        =   7
      Top             =   270
      Width           =   2850
   End
   Begin VB.Label lblEstado 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Index           =   0
      Left            =   1200
      TabIndex        =   6
      ToolTipText     =   "Estado del Escrito"
      Top             =   0
      Width           =   2640
   End
   Begin VB.Label lblEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Escrito"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   270
      Index           =   0
      Left            =   75
      TabIndex        =   5
      Top             =   0
      Width           =   765
   End
   Begin VB.Label lblRecurrente_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Recurrente      :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   4
      Top             =   810
      Width           =   990
   End
   Begin VB.Label lblDocumento_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Documento     :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   3
      Top             =   540
      Width           =   975
   End
   Begin VB.Label lblFechaIngreso_ 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha ingreso :"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   0
      Left            =   75
      TabIndex        =   2
      Top             =   270
      Width           =   975
   End
   Begin VB.Shape sha 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      FillStyle       =   0  'Solid
      Height          =   1275
      Index           =   0
      Left            =   0
      Top             =   0
      Width           =   11505
   End
   Begin VB.Shape sha 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      FillStyle       =   0  'Solid
      Height          =   1275
      Index           =   1
      Left            =   0
      Top             =   1350
      Width           =   11505
   End
   Begin VB.Shape sha 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      FillStyle       =   0  'Solid
      Height          =   1275
      Index           =   2
      Left            =   0
      Top             =   2700
      Width           =   11505
   End
   Begin VB.Shape sha 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      FillStyle       =   0  'Solid
      Height          =   1275
      Index           =   3
      Left            =   0
      Top             =   4050
      Width           =   11505
   End
End
Attribute VB_Name = "cEscrito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo As String = "cEscrito"
Private Type tEscrito_
    Codigo As Integer
    Escrito As String
    Documento As String 'Tipo y numero
    Recurrente As String ' Recurrente y cargo
    FechaIngreso As String
    Estado As String
    IDTiene As Integer
    Observacion As String
    Generado As String
    Grabar As Boolean
    Modificado As Boolean
End Type
Private Moviendo As Boolean
Private tEscrito() As tEscrito_
Private intCantidadRegistros As Integer
Private intPaginaActual As Integer
Private intCantidadPaginas As Integer
Private intCantidadRegistroSobrantes As Integer

Private Const intNumeroVista As Integer = 4

Event Click()

Public Property Get Codigo(intIndex As Integer) As Integer
    
    Codigo = lblCodigo(intIndex).Caption
    
End Property

Public Property Let Codigo(intIndex As Integer, ByVal strValor As Integer)
    
    lblCodigo(intIndex).Caption = strValor
    
End Property

Public Property Get Escrito(intIndex As Integer) As String
    
    Escrito = LblEscrito(intIndex).Caption
    
End Property

Public Property Let Escrito(intIndex As Integer, ByVal strValor As String)
    
    LblEscrito(intIndex).Caption = strValor
    
End Property

Public Property Get Estado(intIndex As Integer) As String
    
    Estado = lblEstado(intIndex).Caption
    
End Property

Public Property Let Estado(intIndex As Integer, ByVal strValor As String)
    
    lblEstado(intIndex).Caption = strValor
    
End Property

Public Property Get FechaIngreso(intIndex As Integer) As String
    
    FechaIngreso = lblFechaIngreso(intIndex).Caption
    
End Property

Public Property Let FechaIngreso(intIndex As Integer, ByVal strValor As String)
    
    lblFechaIngreso(intIndex).Caption = strValor
    
End Property

Public Property Get Recurrente(intIndex As Integer) As String
    Recurrente = lblRecurrente(intIndex).Caption
End Property

Public Property Let Recurrente(intIndex As Integer, ByVal strValor As String)
    
    lblRecurrente(intIndex).Caption = strValor
    
End Property


Public Property Get Documento(intIndex As Integer) As String
    Documento = lblDocumento(intIndex).Caption
End Property

Public Property Let Documento(intIndex As Integer, ByVal strValor As String)
    
    lblDocumento(intIndex).Caption = strValor
    
End Property

Public Property Get Observacion(intIndex As Integer) As String
    
    Observacion = txtObservacion(intIndex).Text
    
End Property

Public Property Let Observacion(intIndex As Integer, ByVal strValor As String)
    
    txtObservacion(intIndex).Text = strValor
    
End Property



Public Sub Graba()
    Dim I As Integer
    For I = 0 To intNumeroVista - 1
        If tEscrito(Val(lblIndex(I).Caption)).Modificado = True Then
            tEscrito(Val(lblIndex(I).Caption)).Observacion = Trim$(txtObservacion(I).Text)
            tEscrito(Val(lblIndex(I).Caption)).Modificado = False
        End If
    Next I
    
    
    Dim objExpediente As clsExpediente, intResultado As Integer
    Set objExpediente = New clsExpediente
    
    For I = 0 To intCantidadRegistros - 1
        If tEscrito(I).Grabar = True Then
            intResultado = objExpediente.ActualizaObservacionEscritos( _
            tEscrito(I).Codigo, tEscrito(I).Observacion)
            tEscrito(I).Grabar = False
        End If
    Next I
    
    Set objExpediente = Nothing
    
    EjecutaConsulta
    
End Sub

Private Sub cmdNavega_Click(Index As Integer)
    
    
    If Index = 0 Then
        Pagina 1
        'lblPagina.Caption = "Pagina 1 de " & intCantidadPaginas
    ElseIf Index = 1 Then
        
        If intPaginaActual - 1 > 0 Then
            
            Pagina intPaginaActual - 1
            '
            
        End If
        
    ElseIf Index = 2 Then
        If intPaginaActual + 1 <= intCantidadPaginas Then
            Pagina intPaginaActual + 1
            'lblPagina.Caption = "Pagina " & intPaginaActual + 1 & " de " & intCantidadPaginas
        End If
    ElseIf Index = 3 Then
        Pagina intCantidadPaginas
        'lblPagina.Caption = "Pagina " & intCantidadPaginas & " de " & intCantidadPaginas
    End If
    
    
End Sub

Private Sub imgVer_Click(Index As Integer)
    
    RaiseEvent Click
    
End Sub

Private Sub TxtObservacion_Change(Index As Integer)
    If Moviendo = True Then Exit Sub
    tEscrito(Val(lblIndex(Index).Caption)).Modificado = True
    tEscrito(Val(lblIndex(Index).Caption)).Grabar = True
End Sub

Private Sub UserControl_Initialize()
    
    Moviendo = False
End Sub

Private Sub UserControl_Resize()
    '    UserControl.Height = 1485 + 20
    '    TxtObservacion.Move 4860, 0, UserControl.Width - 4860
    '    txtGenerado.Move 4860, 690, UserControl.Width - 4860
End Sub

Public Property Let Asignado(ByVal strValor As Boolean)
    'bolAsignado = strValor
End Property

Public Property Get Asignado() As Boolean
    '    Asignado = bolAsignado
End Property

Public Property Get Desabilitado() As Boolean
    Desabilitado = UserControl.Enabled
End Property

Public Property Let Desabilitado(ByVal strValor As Boolean)
    UserControl.Enabled = strValor
End Property

Public Sub EjecutaConsulta(Optional intCodigo As Integer = 0)
    On Error GoTo ControlErrores
    
    Dim strSql As String, I As Integer
    
    If intCodigo = 0 Then
        intCodigo = Val(lblCodigoExpediente.Caption)
    Else
        lblCodigoExpediente.Caption = intCodigo
    End If
    
    strSql = "SELECT Documento.codigo AS Codigo, " & _
    "CASE WHEN Documento.escritonumero <> 0  THEN REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) + '-' + Documento.escritoletra ELSE ' ' END AS escrito, " & _
    "TipoDocumento.nombre AS tipo, Documento.numero As numero, " & _
    "Documento.recurrente AS recurrente, Documento.cargo As cargo, " & _
    "Documento.fechaingreso AS fechaingreso, " & _
    "Estado.nombre AS estado, " & _
    "Documento.idtiene AS idtiene, Documento.observacion " & _
    "From Documento " & _
    "LEFT JOIN TipoDocumento ON Documento.idtipo = TipoDocumento.codigo " & _
    "LEFT JOIN Estado ON Documento.idestado = Estado.codigo " & _
    "Where Documento.idexpediente = " & intCodigo & " Order By Documento.codigo, " & _
    "Documento.escritonumero DESC, Documento.escritoletra Desc"
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    Erase tEscrito
    intCantidadRegistros = 0
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        intCantidadRegistros = Rs.RecordCount
        For I = 0 To Rs.RecordCount - 1
            ReDim Preserve tEscrito(I)
            
            tEscrito(I).Codigo = 0 & Rs!Codigo
            tEscrito(I).Escrito = "" & Rs!Escrito
            tEscrito(I).Documento = "" & Rs!Tipo & " " & Rs!Numero
            tEscrito(I).Recurrente = "" & Rs!Recurrente & " " & Rs!Cargo
            tEscrito(I).FechaIngreso = "" & Rs!FechaIngreso
            tEscrito(I).Estado = "" & Rs!Estado
            tEscrito(I).IDTiene = 0 & Rs!IDTiene
            tEscrito(I).Observacion = "" & Rs!Observacion
            tEscrito(I).Grabar = False
            tEscrito(I).Modificado = False
            
            Rs.MoveNext
            
        Next I
        
        intCantidadPaginas = intCantidadRegistros \ intNumeroVista
        
        
        intCantidadRegistroSobrantes = intCantidadRegistros Mod intNumeroVista
        
        If intCantidadRegistroSobrantes > 0 Then
            intCantidadPaginas = intCantidadPaginas + 1
            
        End If
        
        MuestraGenerados intCodigo
        
        Pagina 1
        
    End If
    Set objConexion = Nothing
    
    Exit Sub
    
ControlErrores:
    
    Set objConexion = Nothing
    
    MostrarError Err, strModulo, "EjecutaConsulta"
    
End Sub

Private Sub Pagina(intPagina As Integer)
    Moviendo = True
    Dim I As Integer, intIndex
    
    intPaginaActual = intPagina
    
    intIndex = (intPagina * intNumeroVista) - intNumeroVista
    
    lblPagina.Caption = "Pagina " & intPagina & " de " & intCantidadPaginas
    
    For I = 0 To intNumeroVista - 1
        If tEscrito(Val(lblIndex(I).Caption)).Modificado = True Then
            tEscrito(Val(lblIndex(I).Caption)).Observacion = Trim$(txtObservacion(I).Text)
            tEscrito(Val(lblIndex(I).Caption)).Modificado = False
        End If
    Next I
    
    For I = 0 To intNumeroVista - 1
        If intIndex + I < intCantidadRegistros Then
            
            lblCodigo(I).Caption = tEscrito(intIndex + I).Codigo
            LblEscrito(I).Caption = tEscrito(intIndex + I).Escrito
            lblEstado(I).Caption = tEscrito(intIndex + I).Estado
            lblFechaIngreso(I).Caption = tEscrito(intIndex + I).FechaIngreso
            lblDocumento(I).Caption = tEscrito(intIndex + I).Documento
            lblRecurrente(I).Caption = tEscrito(intIndex + I).Recurrente
            txtObservacion(I).Text = tEscrito(intIndex + I).Observacion
            txtGenerado(I).Text = tEscrito(intIndex + I).Generado
            lblIndex(I).Caption = intIndex + I
            
            sha(I).Visible = True
            LblEscrito(I).Visible = True
            lblEstado(I).Visible = True
            lblFechaIngreso_(I).Visible = True
            lblFechaIngreso(I).Visible = True
            lblDocumento_(I).Visible = True
            lblDocumento(I).Visible = True
            lblRecurrente_(I).Visible = True
            lblRecurrente(I).Visible = True
            txtObservacion(I).Visible = True
            txtGenerado(I).Visible = True
            imgVer(I).Visible = True
            
        Else
            sha(I).Visible = False
            LblEscrito(I).Visible = False
            lblEstado(I).Visible = False
            lblFechaIngreso_(I).Visible = False
            lblFechaIngreso(I).Visible = False
            lblDocumento_(I).Visible = False
            lblDocumento(I).Visible = False
            lblRecurrente_(I).Visible = False
            lblRecurrente(I).Visible = False
            txtObservacion(I).Visible = False
            txtGenerado(I).Visible = False
            imgVer(I).Visible = False
            
        End If
    Next I
    
    Moviendo = False
End Sub

Public Sub MuestraGenerados(intCodigo As Integer)
    On Error GoTo ControlErrores
    
    Dim strSql As String, I As Integer, J As Integer
    
    strSql = "Select iddocumento, Generados.detalle From Enlace " & _
    "Left Join Generados On Enlace.idgenerados = Generados.codigo " & _
    "Where Enlace.idexpediente = " & intCodigo & " Order by Enlace.iddocumento "
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        For I = 0 To Rs.RecordCount - 1
            For J = 0 To UBound(tEscrito)
                If tEscrito(J).Codigo = Rs!iddocumento Then
                    tEscrito(J).Generado = Trim$("" & tEscrito(J).Generado & Chr(13) & Chr(10) & "- " & Rs!detalle)
                End If
            Next J
            Rs.MoveNext
        Next I
        Pagina 1
    End If
    Set objConexion = Nothing
    Exit Sub
ControlErrores:
    
    Set objConexion = Nothing
    MostrarError Err, strModulo, "MuestraGenerados"
    
End Sub

