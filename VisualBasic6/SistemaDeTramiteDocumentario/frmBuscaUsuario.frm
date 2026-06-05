VERSION 5.00
Begin VB.Form frmBuscaUsuario 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Buscar"
   ClientHeight    =   3630
   ClientLeft      =   2190
   ClientTop       =   4170
   ClientWidth     =   10980
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmBuscaUsuario.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   10980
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
      Left            =   10095
      Picture         =   "frmBuscaUsuario.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Salir del Formulario"
      Top             =   2565
      Width           =   800
   End
   Begin VB.ComboBox cboSexo 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "frmBuscaUsuario.frx":1CD6
      Left            =   5775
      List            =   "frmBuscaUsuario.frx":1CE3
      Style           =   2  'Dropdown List
      TabIndex        =   22
      Top             =   2760
      Width           =   1590
   End
   Begin VB.CommandButton CmdExcel 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "Excel"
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
      Left            =   8295
      Picture         =   "frmBuscaUsuario.frx":1D03
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Imprimir Estadistica"
      Top             =   2565
      Width           =   800
   End
   Begin VB.ComboBox cboEstado 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "frmBuscaUsuario.frx":39CD
      Left            =   8475
      List            =   "frmBuscaUsuario.frx":39DA
      Style           =   2  'Dropdown List
      TabIndex        =   18
      Top             =   945
      Width           =   2430
   End
   Begin VB.TextBox txtTelefono 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1905
      MaxLength       =   100
      TabIndex        =   15
      Tag             =   "Dato"
      Top             =   3210
      Width           =   1455
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1905
      MaxLength       =   100
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   1410
      Width           =   2800
   End
   Begin VB.TextBox TxtEmail1 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      MaxLength       =   100
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   1410
      Width           =   2800
   End
   Begin VB.TextBox txtApellidop 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1905
      MaxLength       =   100
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1860
      Width           =   2800
   End
   Begin VB.TextBox txtApellidom 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   1905
      MaxLength       =   100
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   2310
      Width           =   2800
   End
   Begin VB.TextBox txtUsuario 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   2310
      Width           =   1305
   End
   Begin VB.CommandButton cmdBusca 
      Appearance      =   0  'Flat
      Caption         =   "&Buscar"
      Default         =   -1  'True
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
      Left            =   9195
      Picture         =   "frmBuscaUsuario.frx":39F7
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Buscar"
      Top             =   2565
      Width           =   800
   End
   Begin Documento.cCbo cboArea 
      Height          =   420
      Left            =   1080
      TabIndex        =   25
      Top             =   45
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   741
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
      Height          =   420
      Left            =   1080
      TabIndex        =   26
      Top             =   450
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   741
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
   Begin Documento.cCbo cboCargo 
      Height          =   420
      Left            =   1125
      TabIndex        =   27
      Top             =   945
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   741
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
   Begin Documento.cCbo cboContrato 
      Height          =   420
      Left            =   5760
      TabIndex        =   28
      Top             =   945
      Width           =   1860
      _ExtentX        =   3281
      _ExtentY        =   741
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
   Begin Documento.cCbo cboEstadoCivil 
      Height          =   420
      Left            =   5760
      TabIndex        =   29
      Top             =   1845
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   741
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
   Begin Documento.cCbo cboProfesion 
      Height          =   420
      Left            =   1890
      TabIndex        =   30
      Top             =   2745
      Width           =   2850
      _ExtentX        =   5027
      _ExtentY        =   741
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
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Area"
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
      TabIndex        =   24
      Tag             =   "No"
      Top             =   465
      Width           =   900
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contrato"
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
      Left            =   4815
      TabIndex        =   20
      Tag             =   "No"
      Top             =   945
      Width           =   870
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sexo"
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
      Left            =   4845
      TabIndex        =   19
      Tag             =   "No"
      Top             =   2760
      Width           =   480
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   7755
      TabIndex        =   17
      Tag             =   "No"
      Top             =   945
      Width           =   675
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   16
      Tag             =   "No"
      Top             =   3210
      Width           =   855
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Profesion"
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
      TabIndex        =   14
      Tag             =   "No"
      Top             =   2760
      Width           =   900
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   13
      Tag             =   "No"
      Top             =   1410
      Width           =   735
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Em@il 1"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4845
      TabIndex        =   12
      Tag             =   "No"
      Top             =   1410
      Width           =   765
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Apellido materno"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   11
      Tag             =   "No"
      Top             =   2310
      Width           =   1635
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Apellido paterno"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   15
      TabIndex        =   10
      Tag             =   "No"
      Top             =   1860
      Width           =   1590
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Est Civil"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4845
      TabIndex        =   9
      Tag             =   "No"
      Top             =   1860
      Width           =   780
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Area"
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
      TabIndex        =   8
      Tag             =   "No"
      Top             =   45
      Width           =   450
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   4845
      TabIndex        =   7
      Tag             =   "No"
      Top             =   2310
      Width           =   720
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cargo"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   6
      Tag             =   "No"
      Top             =   960
      Width           =   570
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "frmBuscaUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_EventsHandler As CEventsHandler  'Manejador de eventos
Dim objFunciones As ClsFunciones
Dim drgContacto As DataGrid
Dim Rs As ADODB.Recordset
Public lblCriterio As Label
Private bolActivo As Boolean

Public Property Set EventsHandler(v As CEventsHandler) 'Manejador de eventos
    Set m_EventsHandler = v
End Property

Private Sub cboArea_Click()
    If bolActivo = False Then Exit Sub
    cboSubArea.ID1 = cboArea.Codigo
    cboSubArea.EjecutaConsulta (comboSubArea)
End Sub

Private Sub cboEmpresa_Click()
    cboArea.Borrar
    cboArea.ID1 = cboEmpresa.Codigo
    cboArea.EjecutaConsulta comboArea
End Sub

Private Sub CmdExcel_Click()
    Dim objReporte As clsReporteUsuario
    Set objReporte = New clsReporteUsuario
    objReporte.Excel
    Set objReporte = Nothing
End Sub



Private Sub CmdSalir_Click()
    Unload Me
    Set frmBuscaUsuario = Nothing
End Sub

Private Sub Form_Activate()
    
    If TxtNombre.Visible = True Then TxtNombre.SetFocus
    
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
    
End Sub

Private Sub Form_Load()
    bolActivo = False
    Set Rs = New ADODB.Recordset
    
    Set m_EventsHandler = New CEventsHandler

    cboArea.EjecutaConsulta (comboArea)
    
    cboProfesion.EjecutaConsulta (comboProfesion)
    
    cboEstadoCivil.EjecutaConsulta (comboEstadoCivil)

    
    cboCargo.EjecutaConsulta (comboCargo)
    cboCargo.Ancho 300
    
    cboContrato.EjecutaConsulta (comboContrato)
    cboContrato.Ancho 200
    
    cboEstado.ListIndex = 2
    cboSexo.ListIndex = 0
    
    Set objFunciones = New ClsFunciones
    
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    
    bolActivo = True
    
End Sub

Private Sub cmdBusca_Click()
    
    Dim ObjUsuario As ClsUsuario, strCriterio As String
    Set ObjUsuario = New ClsUsuario
    strCriterio = ObjUsuario.Criterio(Val(cboProfesion.Codigo), _
    Val(cboCargo.Codigo), _
    Val(cboArea.Codigo), _
    Val(cboSubArea.Codigo), _
    Val(cboEstadoCivil.Codigo), _
    Trim$(TxtNombre.Text), _
    Trim$(txtApellidop.Text), _
    Trim$(txtApellidom.Text), _
    Trim$(TxtEmail1.Text), _
    Trim$(txtUsuario.Text), _
    Val(cboEstado.ListIndex), Val(cboSexo.ListIndex), _
    Trim$(txtTelefono.Text), Val(cboContrato.Codigo))
    
    Set ObjUsuario = Nothing
    Dim arrArgumentos
    arrArgumentos = Array(strCriterio, "Hola Jonatan")
    m_EventsHandler.Trigger Nothing, "Busca", arrArgumentos
    Unload Me
    Set frmBuscaUsuario = Nothing
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Set objFunciones = Nothing
End Sub
