VERSION 5.00
Begin VB.Form FrmTelefono 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Comprobar Numero de Telefono"
   ClientHeight    =   1935
   ClientLeft      =   4005
   ClientTop       =   5340
   ClientWidth     =   7410
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   7410
   Begin Documento.cCbo cboTipoTelefono 
      Height          =   420
      Left            =   1710
      TabIndex        =   11
      Top             =   45
      Width           =   3750
      _ExtentX        =   6615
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
   Begin VB.CommandButton cmdCancela 
      Appearance      =   0  'Flat
      Caption         =   "&Cancelar"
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
      Left            =   6525
      Picture         =   "FrmTelefono.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      Tag             =   "Edita"
      ToolTipText     =   "Cancelar"
      Top             =   450
      Width           =   800
   End
   Begin VB.TextBox txtCodigoPais 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   4650
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   6
      Top             =   525
      Width           =   825
   End
   Begin VB.TextBox txtTelefono 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   1650
      MaxLength       =   20
      TabIndex        =   5
      Top             =   1425
      Width           =   1950
   End
   Begin VB.TextBox txtCodigoArea 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   4650
      MaxLength       =   4
      TabIndex        =   4
      Top             =   975
      Width           =   825
   End
   Begin VB.TextBox txtAnexo 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   4425
      MaxLength       =   5
      TabIndex        =   3
      Top             =   1425
      Width           =   1050
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   5625
      Picture         =   "FrmTelefono.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Aceptar"
      Top             =   450
      Width           =   800
   End
   Begin Documento.cCbo cboPais 
      Height          =   420
      Left            =   1710
      TabIndex        =   12
      Top             =   540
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
   Begin Documento.cCbo cboArea 
      Height          =   420
      Left            =   1665
      TabIndex        =   13
      Top             =   945
      Width           =   2895
      _ExtentX        =   5106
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
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Anexo"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   3675
      TabIndex        =   9
      Top             =   1425
      Width           =   765
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   75
      TabIndex        =   8
      Top             =   1425
      Width           =   1065
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Codigo de Area"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   75
      TabIndex        =   7
      Top             =   975
      Width           =   1515
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Pais o Región"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   75
      TabIndex        =   2
      Top             =   525
      Width           =   1515
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo Telefono"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   75
      TabIndex        =   1
      Top             =   75
      Width           =   1590
   End
End
Attribute VB_Name = "FrmTelefono"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private objFunciones As ClsFunciones
Public frmPrincipal_ As Form


Private Sub cboArea_Click()
    txtCodigoArea.Text = String(4 - Len(Trim$(cboArea.Dato1)), "0") & Trim$(cboArea.Dato1)
    
End Sub

Private Sub cboPais_Click()
    txtCodigoPais.Text = String(4 - Len(Trim$(cboPais.Dato1)), "0") & Trim$(cboPais.Dato1)
    cboArea.Borrar
    cboArea.ID1 = cboPais.Codigo
    cboArea.EjecutaConsulta comboCodigoTelefonico
    
End Sub



Private Sub CmdAceptar_Click()
    
    If cboTipoTelefono.Codigo = 0 Then Exit Sub
    If Trim(txtTelefono.Text) <> "" Then
        
        Dim intCodigo As Integer, intCodigoPersonal As Integer, intCodigoTipo As Integer, strTipo As String
        Dim intCodigoPais As Integer, strPais As String, strCodigoPais As String
        Dim intCodigoArea As Integer, strArea As String, strCodigoArea As String, strTelefono As String
        Dim strAnexo As String
        
        intCodigoTipo = cboTipoTelefono.Codigo
        strTipo = cboTipoTelefono.Nombre
        intCodigoPais = cboPais.Codigo
        strPais = cboPais.Nombre
        strCodigoPais = Trim$(txtCodigoPais.Text)
        intCodigoArea = cboArea.Codigo
        strArea = cboArea.Nombre
        strCodigoArea = Trim$(txtCodigoArea.Text)
        strTelefono = txtTelefono.Text
        strAnexo = txtAnexo.Text
        
        
        frmPrincipal_.InsertaTelefono intCodigoPersonal, intCodigoTipo, intCodigoPais, strPais, strCodigoPais, _
        intCodigoArea, strArea, strCodigoArea, strTelefono, strAnexo, strTipo, , 1
        
        frmPrincipal_.cmdTelefono.Enabled = True
        Unload Me
    Else
        MsgBox ("Ingrese el Telefono")
        txtTelefono.SetFocus
        Exit Sub
    End If
End Sub

Private Sub CmdCancela_Click()
    frmPrincipal_.cmdTelefono.Enabled = True
    Unload Me
End Sub

Private Sub Form_Activate()
    If txtTelefono.Visible = True Then txtTelefono.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    cboTipoTelefono.PorDefecto = True
    cboTipoTelefono.EjecutaConsulta (comboTipoTelefono)
    
    cboPais.PorDefecto = True
    cboPais.EjecutaConsulta (comboCodigoPais)
    
    cboArea.PorDefecto = True
    cboArea.ID1 = cboPais.Codigo
    cboArea.EjecutaConsulta (comboCodigoTelefonico)
        
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    
    '  Dim objConexion As New ClsConexion
    '  Dim Rs As New ADODB.Recordset, intResultado As Integer
    '
    '  Set Rs = objConexion.Consulta("SELECT idtipo, idpais, idarea From Ratio ")
    '  If Rs.RecordCount <> 0 Then
    '     cboTipoTelefono.CODIGO = 0 & Rs!idtipo
    '     cboPais.CODIGO = 0 & Rs!idpais
    '     cboArea.CODIGO = 0 & Rs!idarea
    '  End If
    '  Set objConexion = Nothing
    '  Set Rs = Nothing
    
    
    
    
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  Set objFunciones = Nothing
End Sub

Private Sub txtAnexo_GotFocus()
    txtAnexo.SelStart = 0
    txtAnexo.SelLength = Len(txtAnexo.Text)
End Sub

Private Sub txtAnexo_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub

Private Sub txtCodigoArea_GotFocus()
    txtCodigoArea.SelStart = 0
    txtCodigoArea.SelLength = Len(txtCodigoArea.Text)
End Sub

Private Sub TxtCodigoArea_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub


Private Sub txtCodigoArea_Validate(Cancel As Boolean)
    
    txtCodigoArea.Text = String(4 - Len(Trim$(txtCodigoArea.Text)), "0") & Trim$(txtCodigoArea.Text)
    
End Sub

Private Sub txtTelefono_GotFocus()
    txtTelefono.SelStart = 0
    txtTelefono.SelLength = Len(txtTelefono.Text)
End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)
    KeyAscii = objFunciones.Numeros(KeyAscii)
End Sub
