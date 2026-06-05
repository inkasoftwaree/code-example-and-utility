VERSION 5.00
Begin VB.Form frmBuscaPersonal 
   BackColor       =   &H00000000&
   Caption         =   "Busca Usuario"
   ClientHeight    =   3480
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10110
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3480
   ScaleWidth      =   10110
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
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
      Left            =   9225
      Picture         =   "frmBuscaPersonal.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Salir del Formulario"
      Top             =   2400
      Width           =   800
   End
   Begin VB.CommandButton CmdBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000A&
      Caption         =   "Buscar"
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
      Left            =   8325
      Picture         =   "frmBuscaPersonal.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Seleccionar Ubicacion"
      Top             =   2400
      Width           =   800
   End
   Begin VB.ComboBox cboResponsable 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "frmBuscaPersonal.frx":3994
      Left            =   5100
      List            =   "frmBuscaPersonal.frx":39A1
      Style           =   2  'Dropdown List
      TabIndex        =   28
      Top             =   3000
      Width           =   2340
   End
   Begin VB.ComboBox cboActivo 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      ItemData        =   "frmBuscaPersonal.frx":39CC
      Left            =   5100
      List            =   "frmBuscaPersonal.frx":39D9
      Style           =   2  'Dropdown List
      TabIndex        =   27
      Top             =   2325
      Width           =   2340
   End
   Begin VB.TextBox txtUsuario 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   8625
      MaxLength       =   20
      TabIndex        =   17
      Tag             =   "Dato"
      Top             =   975
      Width           =   1380
   End
   Begin VB.CheckBox Check1 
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
      Left            =   150
      TabIndex        =   16
      Tag             =   "Dato"
      Top             =   8475
      Width           =   4140
   End
   Begin VB.TextBox TxtNombre 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   75
      MaxLength       =   50
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   300
      Width           =   2800
   End
   Begin VB.TextBox TxtEmail 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   3000
      MaxLength       =   80
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   975
      Width           =   2760
   End
   Begin VB.TextBox txtApellidop 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   2925
      MaxLength       =   50
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   300
      Width           =   2800
   End
   Begin VB.TextBox txtApellidom 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5775
      MaxLength       =   50
      TabIndex        =   2
      Tag             =   "Dato"
      Top             =   300
      Width           =   2800
   End
   Begin VB.TextBox txtDNI 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   8625
      MaxLength       =   8
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   300
      Width           =   1395
   End
   Begin VB.TextBox txtTelefono 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   5805
      MaxLength       =   15
      TabIndex        =   0
      Tag             =   "Dato"
      Top             =   975
      Width           =   2760
   End
   Begin Documento.cCbo cboEstadoCivil 
      Height          =   390
      Left            =   75
      TabIndex        =   6
      Top             =   975
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin Documento.cCbo cboProfesion 
      Height          =   375
      Left            =   75
      TabIndex        =   7
      Top             =   1650
      Width           =   4965
      _ExtentX        =   8758
      _ExtentY        =   661
      TamañoFuente    =   9.75
   End
   Begin Documento.cCbo cboArea 
      Height          =   390
      Left            =   75
      TabIndex        =   18
      Top             =   2325
      Width           =   4965
      _ExtentX        =   8758
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin Documento.cCbo cboCargo 
      Height          =   390
      Left            =   5100
      TabIndex        =   19
      Top             =   1650
      Width           =   4890
      _ExtentX        =   8625
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin Documento.cCbo cboSubArea 
      Height          =   390
      Left            =   75
      TabIndex        =   20
      Top             =   3000
      Width           =   4965
      _ExtentX        =   8758
      _ExtentY        =   688
      TamañoFuente    =   9.75
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Reponsable Expediente"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5100
      TabIndex        =   26
      Tag             =   "No"
      Top             =   2775
      Width           =   2265
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5100
      TabIndex        =   25
      Tag             =   "No"
      Top             =   2100
      Width           =   675
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cargo"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5100
      TabIndex        =   24
      Tag             =   "No"
      Top             =   1350
      Width           =   570
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8625
      TabIndex        =   23
      Tag             =   "No"
      Top             =   750
      Width           =   720
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad Organica"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   22
      Tag             =   "No"
      Top             =   2775
      Width           =   2655
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Organo"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   21
      Tag             =   "No"
      Top             =   2025
      Width           =   705
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Profesion"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   75
      TabIndex        =   15
      Tag             =   "No"
      Top             =   1425
      Width           =   900
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Nombre"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   14
      Tag             =   "No"
      Top             =   75
      Width           =   735
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Em@il 1"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   3000
      TabIndex        =   13
      Tag             =   "No"
      Top             =   750
      Width           =   765
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Apellido materno"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   5775
      TabIndex        =   12
      Tag             =   "No"
      Top             =   75
      Width           =   1635
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Apellido paterno"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   1
      Left            =   3000
      TabIndex        =   11
      Tag             =   "No"
      Top             =   75
      Width           =   1590
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Est Civil"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   75
      TabIndex        =   10
      Tag             =   "No"
      Top             =   705
      Width           =   780
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DNI"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8625
      TabIndex        =   9
      Tag             =   "No"
      Top             =   75
      Width           =   345
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Index           =   2
      Left            =   5805
      TabIndex        =   8
      Tag             =   "No"
      Top             =   750
      Width           =   855
   End
End
Attribute VB_Name = "frmBuscaPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_EventsHandler As CEventsHandler  'Manejador de eventos
Dim objFunciones As ClsFunciones
Private bolActivo As Boolean
Public Property Set EventsHandler(v As CEventsHandler) 'Manejador de eventos
    Set m_EventsHandler = v
End Property





Private Sub cboArea_Click()
    If bolActivo = False Then Exit Sub
    
    cboSubArea.ID1 = cboArea.Codigo
    cboSubArea.EjecutaConsulta (comboSubArea)
End Sub

Private Sub CmdBuscar_Click()
    
    Dim objUsuario As ClsUsuario, vrtCriterio As Variant
    Set objUsuario = New ClsUsuario
    
    vrtCriterio = objUsuario.Criterio(cboProfesion.Codigo, _
    cboCargo.Codigo, cboArea.Codigo, cboSubArea.Codigo, cboEstadoCivil.Codigo, _
    Trim$(TxtNombre.Text), Trim$(txtApellidop.Text), Trim$(txtApellidom.Text), _
    Trim$(txtDNI.Text), Trim$(TxtEmail.Text), Trim$(txtUsuario.Text), _
    cboActivo.ListIndex, cboResponsable.ListIndex, Trim$(txtTelefono.Text))
    
    If Trim$(vrtCriterio(0)) = "Nancy" Then Exit Sub
    
    Dim arrArgumentos
    arrArgumentos = Array(vrtCriterio(0), vrtCriterio(1))
    
    m_EventsHandler.Trigger Nothing, "Busca", arrArgumentos
    
    Unload Me
    Set frmBuscaPersonal = Nothing
End Sub




Private Sub CmdSalir_Click()
    Unload Me
    Set FrmBusca = Nothing
End Sub


Private Sub Form_Activate()
    If TxtNombre.Visible = True Then TxtNombre.SetFocus
    
End Sub

Private Sub Form_Load()
    
    bolActivo = False
    cboActivo.ListIndex = 0
    cboResponsable.ListIndex = 0
    
    Set objFunciones = New ClsFunciones
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario Me.hwnd
    
    cboArea.EjecutaConsulta (comboArea)
    cboArea.Ancho 400
    
    cboProfesion.EjecutaConsulta (comboProfesion)
    cboProfesion.Ancho 300
    
    cboCargo.EjecutaConsulta (comboCargo)
    cboCargo.Ancho 300
    
    cboEstadoCivil.EjecutaConsulta (comboEstadoCivil)
    
    bolActivo = True
    
End Sub


Private Sub Form_Terminate()
    Set objFunciones = Nothing
End Sub




Private Sub txtApellidom_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub txtApellidop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub txtDNI_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub txtDNI_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub



Private Sub TxtEmail_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub TxtNombre_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub txtTelefono_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub

Private Sub txtUsuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        CmdBuscar_Click
    End If
End Sub
