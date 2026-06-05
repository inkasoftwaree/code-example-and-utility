VERSION 5.00
Begin VB.Form FrmConsultaLista 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Consulta de Lista de Candidato"
   ClientHeight    =   6675
   ClientLeft      =   45
   ClientTop       =   285
   ClientWidth     =   9570
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6675
   ScaleWidth      =   9570
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox LstReporte 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      ItemData        =   "FrmConsultaLista.frx":0000
      Left            =   6300
      List            =   "FrmConsultaLista.frx":0002
      Style           =   1  'Checkbox
      TabIndex        =   39
      Top             =   2760
      Width           =   2235
   End
   Begin VB.ListBox LstCandidatoValido 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      ItemData        =   "FrmConsultaLista.frx":0004
      Left            =   6300
      List            =   "FrmConsultaLista.frx":0006
      Style           =   1  'Checkbox
      TabIndex        =   38
      Top             =   5160
      Width           =   2235
   End
   Begin VB.ListBox LstDefinitivo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      ItemData        =   "FrmConsultaLista.frx":0008
      Left            =   60
      List            =   "FrmConsultaLista.frx":000A
      Style           =   1  'Checkbox
      TabIndex        =   37
      Top             =   3960
      Width           =   2055
   End
   Begin VB.ListBox LstTacha 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      ItemData        =   "FrmConsultaLista.frx":000C
      Left            =   2160
      List            =   "FrmConsultaLista.frx":000E
      Style           =   1  'Checkbox
      TabIndex        =   36
      Top             =   3960
      Width           =   2055
   End
   Begin VB.ListBox LstOrganizacion 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1140
      ItemData        =   "FrmConsultaLista.frx":0010
      Left            =   60
      List            =   "FrmConsultaLista.frx":0012
      Style           =   1  'Checkbox
      TabIndex        =   35
      Top             =   2760
      Width           =   4155
   End
   Begin VB.ListBox LstProceso 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1140
      ItemData        =   "FrmConsultaLista.frx":0014
      Left            =   60
      List            =   "FrmConsultaLista.frx":0016
      Style           =   1  'Checkbox
      TabIndex        =   33
      Top             =   60
      Width           =   9435
   End
   Begin VB.ListBox LstLista 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   870
      ItemData        =   "FrmConsultaLista.frx":0018
      Left            =   60
      List            =   "FrmConsultaLista.frx":001A
      Style           =   1  'Checkbox
      TabIndex        =   32
      Top             =   4620
      Width           =   1995
   End
   Begin VB.CommandButton CmdExcel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "Reporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   2175
      Picture         =   "FrmConsultaLista.frx":001C
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Reporte en Excel"
      Top             =   4635
      Width           =   800
   End
   Begin VB.CommandButton Command3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Imagenes"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   3960
      Picture         =   "FrmConsultaLista.frx":1CE6
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Imagenes"
      Top             =   4635
      Width           =   885
   End
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Crear Directorioa"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1665
      Left            =   7140
      Picture         =   "FrmConsultaLista.frx":39B0
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   6960
      Width           =   1695
   End
   Begin VB.CommandButton CmdLectura 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Escanear Ruta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4980
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir Todo el Expediente Referente al Documento Seleccionado"
      Top             =   6960
      Width           =   2055
   End
   Begin VB.CommandButton CmdReporte 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      Caption         =   "&Reporte"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   950
      Left            =   3060
      Picture         =   "FrmConsultaLista.frx":567A
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Reporte"
      Top             =   4620
      Width           =   800
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   4935
      Picture         =   "FrmConsultaLista.frx":7344
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Salir"
      Top             =   4800
      Width           =   600
   End
   Begin VB.CommandButton CmdJurado 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6525
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaLista.frx":800E
      Style           =   1  'Graphical
      TabIndex        =   8
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   1575
      Width           =   40
   End
   Begin VB.CommandButton CmdOrganizacion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   60
      Picture         =   "FrmConsultaLista.frx":8158
      Style           =   1  'Graphical
      TabIndex        =   0
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar ubicacion de la Organizacion Politica"
      Top             =   1590
      Width           =   40
   End
   Begin VB.CommandButton CmdDistrito 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5790
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaLista.frx":82A2
      Style           =   1  'Graphical
      TabIndex        =   6
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar distrito"
      Top             =   2325
      Width           =   40
   End
   Begin VB.CommandButton CmdProvincia 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2775
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaLista.frx":83EC
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar provincia"
      Top             =   2325
      Width           =   40
   End
   Begin VB.CommandButton CmdRegion 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   2.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   60
      MaskColor       =   &H00000000&
      Picture         =   "FrmConsultaLista.frx":8536
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Dato"
      ToolTipText     =   "Selecionar region"
      Top             =   2325
      Width           =   40
   End
   Begin VB.ComboBox CboEstadistica 
      Appearance      =   0  'Flat
      BackColor       =   &H00000040&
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
      Height          =   360
      ItemData        =   "FrmConsultaLista.frx":8680
      Left            =   6300
      List            =   "FrmConsultaLista.frx":8682
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Tag             =   "Dato"
      Top             =   5820
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.ListBox LstTipo 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1680
      ItemData        =   "FrmConsultaLista.frx":8684
      Left            =   6300
      List            =   "FrmConsultaLista.frx":8686
      Style           =   1  'Checkbox
      TabIndex        =   14
      Top             =   3420
      Width           =   2220
   End
   Begin VB.OptionButton OptVer 
      BackColor       =   &H00000000&
      Caption         =   "&Reportes"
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
      Left            =   4815
      TabIndex        =   11
      Top             =   2790
      Value           =   -1  'True
      Width           =   1230
   End
   Begin VB.OptionButton OptVer 
      BackColor       =   &H00000000&
      Caption         =   "&Estadisticas"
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
      Left            =   4740
      TabIndex        =   9
      Top             =   5820
      Width           =   1545
   End
   Begin VB.TextBox TxtDetalle 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1320
      TabIndex        =   12
      Tag             =   "Dato"
      Top             =   6240
      Width           =   8175
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Organización Politica"
      BeginProperty Font 
         Name            =   "Tahoma"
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
      TabIndex        =   34
      Top             =   1275
      Width           =   1770
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Región"
      BeginProperty Font 
         Name            =   "Tahoma"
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
      TabIndex        =   31
      Top             =   2025
      Width           =   585
   End
   Begin VB.Label LblJurado 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   6525
      TabIndex        =   24
      Tag             =   "Dato"
      Top             =   1575
      Width           =   2940
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "&Jurado Electoral Especial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   6525
      TabIndex        =   7
      Tag             =   "No"
      Top             =   1275
      Width           =   2115
   End
   Begin VB.Label LblIdJurado 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   9150
      TabIndex        =   23
      Tag             =   "Dato"
      Top             =   1275
      Visible         =   0   'False
      Width           =   60
   End
   Begin VB.Label LblIDOrganizacion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3600
      TabIndex        =   22
      Top             =   1275
      Visible         =   0   'False
      Width           =   75
   End
   Begin VB.Label LblOrganizacion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      TabIndex        =   21
      ToolTipText     =   "Hacer un Click para Borrar la Organizacion Politica"
      Top             =   1590
      Width           =   6345
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Distrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5775
      TabIndex        =   5
      Tag             =   "No"
      Top             =   2025
      Width           =   600
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Provincia"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2775
      TabIndex        =   3
      Tag             =   "No"
      Top             =   2025
      Width           =   765
   End
   Begin VB.Label LblDistrito 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      TabIndex        =   20
      Tag             =   "Dato"
      Top             =   2325
      Width           =   3720
   End
   Begin VB.Label LblProvincia 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   2775
      TabIndex        =   19
      Tag             =   "Dato"
      Top             =   2325
      Width           =   2955
   End
   Begin VB.Label LblRegion 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      TabIndex        =   18
      Tag             =   "Dato"
      Top             =   2325
      Width           =   2625
   End
   Begin VB.Label LblIDDistrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7365
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   2085
      Visible         =   0   'False
      Width           =   60
   End
   Begin VB.Label LblIDProvincia 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4365
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   2085
      Visible         =   0   'False
      Width           =   75
   End
   Begin VB.Label LblIDRegion 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   960
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   2085
      Visible         =   0   'False
      Width           =   75
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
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
      Left            =   60
      TabIndex        =   1
      Top             =   2085
      Width           =   75
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Encabezado"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   60
      TabIndex        =   13
      Tag             =   "No"
      Top             =   6240
      Width           =   1185
   End
End
Attribute VB_Name = "FrmConsultaLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents o As ClsArchivo
Attribute o.VB_VarHelpID = -1

Private Type ME1
  BuscaCandidato As String
  BuscaLista As String
  DETALLE As String
End Type
Private Tbusca As ME1

Private Sub CmdExcel_Click()
  If Pbusca = True Then
     Call BasConsultaLista.PUbicacionExcel(Tbusca.BuscaLista & Tbusca.BuscaCandidato, LstReporte.Selected(1))
  End If
End Sub

Private Sub CmdLectura_Click()

    Set o = New ClsArchivo
    PEjecuta "DELETE FROM Ruta"
    o.GetFilesFromPath Glo.RUTAIMAGEN, , ""
    Set o = Nothing
    
End Sub


Private Sub CmdReporte_Click()

  If Pbusca = True Then
     If OptVer(0).Value = True Then
        If CboEstadistica.ListIndex = 0 Then Call BasConsultaLista.PConResumenListaRegion(Tbusca.BuscaLista, Tbusca.DETALLE)
        If CboEstadistica.ListIndex = 1 Then Call BasConsultaLista.PConResumenListaProvincia(Tbusca.BuscaLista, Tbusca.DETALLE)
        If CboEstadistica.ListIndex = 2 Then Call BasConsultaLista.PConResumenListaDistrito(Tbusca.BuscaLista, Tbusca.DETALLE)
        If CboEstadistica.ListIndex = 3 Then Call BasConsultaLista.PConResumenListaJurado(Tbusca.BuscaLista, Tbusca.DETALLE)
       ElseIf OptVer(1).Value = True Then
        Call BasConsultaLista.PUbicacion(Tbusca.BuscaLista, Tbusca.BuscaCandidato, _
        Tbusca.DETALLE, LstReporte.Selected(1))
              
     End If
  End If
  
End Sub

Private Sub Command3_Click()

   Dim Criterio As String, UBIGEO As String
    
      
   UBIGEO = String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption) & _
   String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
   String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption)
      
   If UBIGEO <> "000000" Then
      Criterio = SQLParams(" AND ruta LIKE '%?%'", _
      (String(2 - Len(Trim(LblIDRegion.Caption)), "0") & Trim(LblIDRegion.Caption)) & _
      String(2 - Len(Trim(LblIDProvincia.Caption)), "0") & Trim(LblIDProvincia.Caption) & _
      String(2 - Len(Trim(LblIDDistrito.Caption)), "0") & Trim(LblIDDistrito.Caption))
   End If
   
   If Val(Trim(LblIDOrganizacion.Caption)) <> 0 Then
      Criterio = Criterio & SQLParams(" AND ruta LIKE '%?%'", _
      String(5 - Len(Trim(LblIDOrganizacion.Caption)), "0") & Trim(LblIDOrganizacion.Caption))
   End If
    
   If Trim(Criterio) = "" Then Exit Sub
   
   PConsulta 0, SQLParams("SELECT ruta FROM Ruta WHERE LEFT(ruta,1) <> ':' ?  ", Criterio)
   
   TConsulta.Criterio = Criterio
   
   FrmfOTO.Show vbModal
    
 
    
End Sub



Private Sub LstReporte_Click()
    If LstReporte.Selected(0) = False Then
       LstReporte.Selected(0) = True
    End If
End Sub

Private Sub o_ComienzoExploracion()
   CmdLectura.Enabled = False
   
End Sub

Private Sub o_FinalExploracion()
   CmdLectura.Enabled = True
End Sub


Private Sub CmdDistrito_Click()
  If Val(Trim(LblIDProvincia.Caption)) = 0 Then
     Exit Sub
  End If

  TConsulta.Pin = False
  TConsulta.NOMBRE = "Distrito"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  TConsulta.IDD = Val(Trim(LblIDProvincia.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDDistrito.Caption = TConsulta.ID
     LblDistrito.Caption = TConsulta.NOMBRE
  End If

End Sub

Private Sub CmdJurado_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Jurado"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIdJurado.Caption = TConsulta.ID
     LblJurado.Caption = TConsulta.NOMBRE
  End If
  
End Sub

Private Sub CmdOrganizacion_Click()

  
  Glo.CONSULTA = "Organizacion"
  
  TOrganizacion.Pin = False
  FrmBuscaOrganizacion.Show vbModal
  
  If TOrganizacion.Pin = True Then

     LblIDRegion.Caption = ""
     LblRegion.Caption = ""
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblIDDistrito.Caption = ""
     LblDistrito.Caption = ""

  
     LblIDOrganizacion.Caption = TOrganizacion.CODIGO
     LblOrganizacion.Caption = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
     LblOrganizacion.ToolTipText = TOrganizacion.TIPO & " " & TOrganizacion.DENOMINACION
    
     LblIDRegion.Caption = "" & TOrganizacion.IDREGION
     LblRegion.Caption = "" & TOrganizacion.REGION

     LblIDProvincia.Caption = "" & TOrganizacion.IDPROVINCIA
     LblProvincia.Caption = "" & TOrganizacion.PROVINCIA

     LblIDDistrito.Caption = "" & TOrganizacion.IDDISTRITO
     LblDistrito.Caption = "" & TOrganizacion.DISTRITO
  End If
End Sub

Private Sub CmdProvincia_Click()
  If Val(Trim(LblIDRegion.Caption)) = 0 Then
     Exit Sub
  End If
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Provincia"
  TConsulta.ID = Val(Trim(LblIDRegion.Caption))
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDProvincia.Caption = TConsulta.ID
     LblProvincia.Caption = TConsulta.NOMBRE
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
     CmdDistrito.SetFocus
  End If
End Sub

Private Sub CmdRegion_Click()
  TConsulta.Pin = False
  TConsulta.NOMBRE = "Region"
  FrmBuscaTipo.Show vbModal
  If TConsulta.Pin = True Then
     LblIDRegion.Caption = TConsulta.ID
     LblRegion.Caption = TConsulta.NOMBRE
          
     LblIDProvincia.Caption = ""
     LblProvincia.Caption = ""
     LblDistrito.Caption = ""
     LblIDDistrito.Caption = ""
  End If
  

End Sub

Private Sub CmdSalir_Click()
  Unload Me
End Sub



Private Sub Command2_Click()
'
'    Dim I As Integer, J As Integer, REGION, PROVINCIA, DISTRITO, SRE
'    Dim R As Double, P As Double, D As Double, sConsulta As String
'    'GION , SPROVINCIA, SDISTRITO, TODO
'    'MkDir "c:\MIDIR"
'
'   SqlOrganizacion = " SELECT REPLICATE('0', 5 - LEN(Organizacion.codigo)) + CONVERT(nvarchar(5), Organizacion.codigo) AS codigo , " & _
'   "LEFT(Ubigeo.ubigeo,2) + '0000' AS ubigeoregion, LEFT(Ubigeo.ubigeo,4) + '00' AS ubigeoprovincia, " & _
'   "Ubigeo.ubigeo AS ubigeodistrito, " & _
'   "Ubigeo.distrito AS distrito, Ubigeo.provincia AS provincia, Ubigeo.region AS region, " & _
'   "Organizacion.denominacion AS organizacion " & _
'   "FROM Lista LEFT JOIN Organizacion ON Lista.idorganizacion = Organizacion.codigo " & _
'   "LEFT JOIN Ubigeo ON Lista.ubigeo = Ubigeo.ubigeo " & _
'   "WHERE Lista.IDTIPO = 3  AND (Lista.estado <> '2' AND Lista.estado <> '0')  " & _
'   "ORDER BY Ubigeo.region, Ubigeo.provincia, " & _
'   "Ubigeo.distrito, Organizacion.denominacion "
'   PConsulta 100, SqlOrganizacion
'
'   'sConsulta = "SELECT ubigeo, ubiregion AS codigo, region AS nombre FROM Ubigeo " & _
'   "WHERE provincia IS NULL ORDER BY region"
'   'PConsulta 100, sConsulta
'    Dim MiArchivo As String
'   If RShape.RecordCount <> 0 Then
'      RShape.MoveFirst
'
'
'       For R = 0 To RShape.RecordCount - 1
'          ' MkDir "C:\FICHAS\" & Trim(RShape!REGION) & "-" & Trim(RShape!ubigeoregion) & "\[LISTA REGIONAL]\" & _
'           RShape!ORGANIZACION & "-" & RShape!CODIGO
'
'           'sConsulta = "SELECT ubigeo, ubiprovincia AS codigo, provincia AS nombre FROM Ubigeo " & _
'           "WHERE (distrito IS NULL) AND (ubiprovincia > 0) AND ubiregion = '?' ORDER BY provincia"
'           'PConsulta 1, SQLParams(sConsulta, RShape!CODIGO)
'
'
'           'If Rs1.RecordCount <> 0 Then
'             ' Rs1.MoveFirst
'              'For P = 0 To Rs1.RecordCount - 1
'                  'MkDir "C:\FICHAS\" & Trim(RShape!NOMBRE) & "-" & Trim(RShape!UBIGEO) & "\" & _
'                  'Rs1!NOMBRE & "-" & Rs1!UBIGEO & "\[CONSEJO PROVINICIAL]"
'
'                  'MkDir "C:\FICHAS\" & Trim(RShape!REGION) & "-" & Trim(RShape!ubigeoregion) & _
'                  "\" & RShape!PROVINCIA & "-" & RShape!UBIGEOprovincia & "\[LISTA PROVINCIAL]\" & _
'                  RShape!ORGANIZACION & "-" & RShape!CODIGO
'
'                 ' sConsulta = "SELECT ubigeo, ubidistrito AS codigo , distrito AS nombre FROM Ubigeo " & _
'                 ' "WHERE (ubidistrito > 0) AND ubiregion = '?' AND ubiprovincia = '?' ORDER BY distrito"
'                 ' PConsulta 0, SQLParams(sConsulta, RShape!CODIGO, Rs1!CODIGO)
'
'                 'If RsC.RecordCount <> 0 Then
'                  '   RsC.MoveFirst
'                    ' For D = 0 To RsC.RecordCount - 1
'                         'MkDir "C:\FICHAS\" & Trim(RShape!NOMBRE) & "-" & Trim(RShape!UBIGEO) & "\" & _
'                     '     Rs1!NOMBRE & "-" & Rs1!UBIGEO & "\" & RsC!NOMBRE & "-" & RsC!UBIGEO
'
'                   MiArchivo = ""
'                       MiArchivo = Dir("C:\FICHAS\" & Trim(RShape!REGION) & "-" & Trim(RShape!ubigeoREGION) & _
'                  "\" & RShape!PROVINCIA & "-" & RShape!UBIGEOprovincia & "\" & _
'                  RShape!DISTRITO & "-" & RShape!ubigeodistrito & "\" & _
'                  RShape!ORGANIZACION & "-" & RShape!CODIGO, vbDirectory)
'
'                  If Trim(MiArchivo) = "" Then
'
'                    MkDir "C:\FICHAS\" & Trim(RShape!REGION) & "-" & Trim(RShape!ubigeoREGION) & _
'                  "\" & RShape!PROVINCIA & "-" & RShape!UBIGEOprovincia & "\" & _
'                  RShape!DISTRITO & "-" & RShape!ubigeodistrito & "\" & _
'                  RShape!ORGANIZACION & "-" & RShape!CODIGO
'
'                    End If
'
'
'                        ' RsC.MoveNext
'                     'Next D
'                  'End If
'                 ' Rs.MoveNext
'              'Next P
'          ' End If
'           RShape.MoveNext
'       Next R
       
'    End If
    
    
       


End Sub

Private Sub Form_Load()

  Call LlenarRegistros

  CboEstadistica.AddItem "Región"
  CboEstadistica.AddItem "Provincia"
  CboEstadistica.AddItem "Distrito"
  CboEstadistica.AddItem "Jurado"
  CboEstadistica.ListIndex = 0

  
  If PDirectorioExiste(Glo.RUTAIMAGEN) = False Then
     Command3.Enabled = False
     MsgBox ("La Ruta de Imgenes no existe")
  End If
  
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Call Cerrar
End Sub

Private Sub o_ArchivoEncontrado(ByVal NombreArchivo As String)
  'List1.AddItem NombreArchivo
End Sub


Private Sub o_CarpetaEncontrada(NombreCarpeta As String, Vista As String)

      Dim Texto As String
      Dim sText As Variant, J As Integer
      Texto = NombreCarpeta
      sText = Split(NombreCarpeta, "\")
      Texto = ""
      For J = LBound(sText) To UBound(sText)
          If IsNumeric(Left(Right(sText(J), 6), 1)) Then
             Texto = Texto & "-" & Left(sText(J), Len(sText(J)) - 7)
            ElseIf IsNumeric(Left(Right(sText(J), 5), 1)) Then
             Texto = Texto & "-" & Left(sText(J), Len(sText(J)) - 6)
            ElseIf UCase(Right(sText(J), 9)) = "REGIONAL]" Then
             Texto = Texto & "-" & sText(J)
            ElseIf UCase(Right(sText(J), 11)) = "PROVINCIAL]" Then
            Texto = Texto & "-" & sText(J)
          End If
      Next J
     'Replace
     's = "h:\AYACUCHO-050000\CANGALLO-050200\CANGALLO-050201\"
  PEjecuta SQLParams("INSERT INTO Ruta (ruta,vista) VALUES ('?','?')", NombreCarpeta, Texto)
  
End Sub


Private Sub LblDistrito_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

    If Button = 1 Then
       CmdDistrito_Click
     ElseIf Button = 2 Then
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
    
End Sub

Private Sub LblJurado_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdJurado_Click
     ElseIf Button = 2 Then
       LblIdJurado.Caption = 0
       LblJurado.Caption = ""

    End If
End Sub

Private Sub LblOrganizacion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdOrganizacion_Click
     ElseIf Button = 2 Then
       LblIDOrganizacion.Caption = 0
       LblOrganizacion.Caption = ""
    End If
End Sub




Private Sub LblProvincia_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdProvincia_Click
     ElseIf Button = 2 Then
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub LblRegion_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then
       CmdRegion_Click
     ElseIf Button = 2 Then
       LblIDRegion.Caption = 0
       LblRegion.Caption = ""
       LblIDProvincia.Caption = 0
       LblProvincia.Caption = ""
       LblIDDistrito.Caption = 0
       LblDistrito.Caption = ""
    End If
End Sub

Private Sub OptVer_Click(Index As Integer)
  If OptVer(0).Value = True Then
     CboEstadistica.Visible = True
     LstTipo.Visible = False
     LstReporte.Visible = False
     LstCandidatoValido.Visible = False
    ElseIf OptVer(1).Value = True Then
     CboEstadistica.Visible = False
     LstTipo.Visible = True
     LstReporte.Visible = True
     LstCandidatoValido.Visible = True
  End If
End Sub
Private Sub LlenarRegistros()
     If RsC.State = adStateOpen Then RsC.Close
      sSql = "SELECT CODIGO, NOMBRE FROM TipoCandidato ORDER BY CODIGO"
      RsC.Source = sSql
      RsC.Open
      If RsC.RecordCount > 0 Then RsC.MoveFirst
      For i = 0 To RsC.RecordCount - 1
          LstTipo.AddItem "" & RsC!NOMBRE
          LstTipo.ItemData(LstTipo.NewIndex) = "" & RsC!CODIGO
          LstTipo.Selected(LstTipo.NewIndex) = True
          RsC.MoveNext
      Next i
      RsC.Close

      LstReporte.AddItem "Ver Organización"
      LstReporte.Selected(LstReporte.NewIndex) = True
      LstReporte.AddItem "Ver Candidatos"
      
      LstLista.AddItem "Lista Regional"
      LstLista.ItemData(LstLista.NewIndex) = "1"
      LstLista.Selected(LstLista.NewIndex) = True
      LstLista.AddItem "Lista Provincial"
      LstLista.ItemData(LstLista.NewIndex) = "2"
      LstLista.Selected(LstLista.NewIndex) = True
      LstLista.AddItem "Lista Distrital"
      LstLista.ItemData(LstLista.NewIndex) = "3"
      LstLista.Selected(LstLista.NewIndex) = True
      
      LstOrganizacion.AddItem "Organización Politica Nacional"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "1"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Regional"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "2"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Local Provincial"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "3"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      LstOrganizacion.AddItem "Organización Politica Local Distrital"
      LstOrganizacion.ItemData(LstOrganizacion.NewIndex) = "4"
      LstOrganizacion.Selected(LstOrganizacion.NewIndex) = True
      
      LstDefinitivo.AddItem "Lista Definitiva"
      LstDefinitivo.ItemData(LstDefinitivo.NewIndex) = "1"
      LstDefinitivo.Selected(LstDefinitivo.NewIndex) = True
      LstDefinitivo.AddItem "Lista Provicional"
      LstDefinitivo.ItemData(LstDefinitivo.NewIndex) = "0"
      LstDefinitivo.Selected(LstDefinitivo.NewIndex) = False
      
      LstTacha.AddItem "Sin Tacha"
      LstTacha.ItemData(LstTacha.NewIndex) = "1"
      LstTacha.Selected(LstTacha.NewIndex) = True
      LstTacha.AddItem "Con Tacha"
      LstTacha.ItemData(LstTacha.NewIndex) = "0"
      LstTacha.Selected(LstTacha.NewIndex) = False
      
      LstCandidatoValido.AddItem "Candidato Valido"
      LstCandidatoValido.ItemData(LstCandidatoValido.NewIndex) = "1"
      LstCandidatoValido.Selected(LstCandidatoValido.NewIndex) = True
      LstCandidatoValido.AddItem "Candidato Invalido"
      LstCandidatoValido.ItemData(LstCandidatoValido.NewIndex) = "0"
      LstCandidatoValido.Selected(LstCandidatoValido.NewIndex) = False
      
      PConsulta 0, "SELECT codigo, nombre FROM TipoProceso"
      If RsC.RecordCount > 0 Then RsC.MoveFirst
      For i = 0 To RsC.RecordCount - 1
          LstProceso.AddItem "" & RsC!NOMBRE
          LstProceso.ItemData(LstProceso.NewIndex) = "" & RsC!CODIGO
          LstProceso.Selected(LstProceso.NewIndex) = True
          RsC.MoveNext
      Next i
      RsC.Close

End Sub
Function Pbusca() As Boolean

   Dim sStringTemp As String
   Pbusca = False
   Tbusca.BuscaLista = ""
   Tbusca.BuscaCandidato = ""
   Tbusca.DETALLE = ""
      
   'Proceso Electoral
   sStringTemp = ""
   For i = 0 To LstProceso.ListCount - 1
       If LstProceso.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Lista.idproceso <> '" & LstProceso.ItemData(i) & "'   "
       End If
   Next i
'   If Trim(sStringTemp) <> "" Then
'      sStringTemp = Mid(sStringTemp, 5)
'      'sStringTemp = " AND (" & sStringTemp & ") "
'   End If
   Tbusca.BuscaLista = sStringTemp
   
   'Organizacion Politica
   sStringTemp = ""
   For i = 0 To LstOrganizacion.ListCount - 1
       If LstOrganizacion.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Organizacion.idtipo <> '" & LstOrganizacion.ItemData(i) & "'   "
       End If
   Next i
'   If Trim(sStringTemp) <> "" Then
'      sStringTemp = Mid(sStringTemp, 5)
'      'sStringTemp = " AND (" & sStringTemp & ") "
'   End If
   Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
   
   'Tipo de Candidato
   If LstReporte.Selected(1) = True Then
        sStringTemp = ""
        For i = 0 To LstTipo.ListCount - 1
            If LstTipo.Selected(i) = False Then
               sStringTemp = sStringTemp & " AND Candidato.idtipo <> '" & LstTipo.ItemData(i) & "'   "
            End If
        Next i
'        If Trim(sStringTemp) <> "" Then
'           sStringTemp = Mid(sStringTemp, 5)
'           'sStringTemp = " AND (" & sStringTemp & ") "
'        End If
        Tbusca.BuscaCandidato = sStringTemp
   End If
   
   'Candidato invalidos o validos
   If LstReporte.Selected(1) = True Then
      sStringTemp = ""
      For i = 0 To LstCandidatoValido.ListCount - 1
          If LstCandidatoValido.Selected(i) = False Then
             sStringTemp = sStringTemp & " AND Clase.le <> '" & LstCandidatoValido.ItemData(i) & "'   "
          End If
      Next i
'      If Trim(sStringTemp) <> "" Then
'         sStringTemp = Mid(sStringTemp, 4)
'         'sStringTemp = " AND (" & sStringTemp & ") "
'      End If
      Tbusca.BuscaCandidato = Tbusca.BuscaCandidato & sStringTemp
   End If

   'Tipo de Listas
   sStringTemp = ""
   For i = 0 To LstLista.ListCount - 1
       If LstLista.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Lista.idtipo <> '" & LstLista.ItemData(i) & "'   "
       End If
   Next i
'   If Trim(sStringTemp) <> "" Then
'      sStringTemp = Mid(sStringTemp, 5)
'      'sStringTemp = " AND (" & sStringTemp & ") "
'   End If
   Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
   
   'Listas Definitiva
   sStringTemp = ""
   For i = 0 To LstDefinitivo.ListCount - 1
       If LstDefinitivo.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Lista.inscripcion <> '" & LstDefinitivo.ItemData(i) & "'   "
       End If
   Next i
'   If Trim(sStringTemp) <> "" Then
'      sStringTemp = Mid(sStringTemp, 5)
'      'sStringTemp = " AND (" & sStringTemp & ") "
'   End If
   Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp
   
   'Listas Tachado
   sStringTemp = ""
   For i = 0 To LstTacha.ListCount - 1
       If LstTacha.Selected(i) = False Then
          sStringTemp = sStringTemp & " AND Lista.estado <> '" & LstTacha.ItemData(i) & "'   "
       End If
   Next i
'   If Trim(sStringTemp) <> "" Then
'      sStringTemp = Mid(sStringTemp, 5)
'      'sStringTemp = " AND (" & sStringTemp & ") "
'   End If
   Tbusca.BuscaLista = Tbusca.BuscaLista & sStringTemp

   
   'Criterio de ubicacion y Organizacion
   If Val(Trim(LblIDRegion.Caption)) <> 0 Then
      Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubiregion = " & Val(Trim(LblIDRegion.Caption)) & " "
   End If

   If Val(Trim(LblIDProvincia.Caption)) <> 0 Then
      Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubiprovincia = " & Val(Trim(LblIDProvincia.Caption)) & " "
   End If
   
   If Val(Trim(LblIDDistrito.Caption)) <> 0 Then
      Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.ubidistrito = " & Val(Trim(LblIDDistrito.Caption)) & " "
   End If
   
   If Val(Trim(LblIdJurado.Caption)) <> 0 Then
      Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Ubigeo.idjurado = " & Val(Trim(LblIdJurado.Caption))
   End If
   
   If Val(Trim(LblIDOrganizacion.Caption)) <> 0 Then
      Tbusca.BuscaLista = Tbusca.BuscaLista & " AND Lista.idorganizacion = " & Val(Trim(LblIDOrganizacion.Caption)) & " "
   End If
   
   If Trim(TxtDetalle.Text) = "" Then
      Tbusca.DETALLE = Trim(TxtDetalle.Text)
   End If
  
  If Trim(Tbusca.BuscaLista) <> "" Then
     Pbusca = True
  End If
  

End Function

