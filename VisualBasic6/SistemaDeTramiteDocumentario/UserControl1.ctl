VERSION 5.00
Begin VB.UserControl ctrTelefono 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackStyle       =   0  'Transparent
   ClientHeight    =   2355
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8280
   ClipBehavior    =   0  'None
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   11.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   2355
   ScaleWidth      =   8280
   Begin VB.TextBox txtAnexo 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   5925
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   4
      Top             =   75
      Width           =   900
   End
   Begin VB.TextBox txtCodigoArea 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   3375
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   3
      Top             =   75
      Width           =   600
   End
   Begin VB.TextBox txtTelefono 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Index           =   0
      Left            =   4050
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   2
      Top             =   75
      Width           =   1800
   End
   Begin VB.ComboBox cboTipo 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   75
      Locked          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   75
      Width           =   2550
   End
   Begin VB.TextBox txtCodigoPais 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   2700
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   0
      Top             =   75
      Width           =   600
   End
End
Attribute VB_Name = "ctrTelefono"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public EstadoActualizacion As Byte
Event CausaClick()
Event OpcionClick()

Public Property Get CodigoEleccion() As Integer
     CodigoEleccion = Val(ChkEleccion.Tag)
End Property

Public Property Let CodigoEleccion(ByVal vNewValue As Integer)
    ChkEleccion.Tag = vNewValue
End Property

Public Property Get NombreEleccion() As String
      NombreEleccion = ChkEleccion.Caption
End Property

Public Property Let NombreEleccion(ByVal vNewValue As String)
    ChkEleccion.Caption = vNewValue
    ChkEleccion.ToolTipText = vNewValue
End Property

Public Property Get FechaEleccion() As String
      FechaEleccion = ChkEleccion.ToolTipText
End Property
Public Property Let FechaEleccion(ByVal vNewValue As String)
    ChkEleccion.ToolTipText = vNewValue
End Property

Public Property Get CodigoMotivo() As Integer
    CodigoMotivo = CboMotivo.ListIndex + 1
End Property

Public Property Let CodigoMotivo(ByVal vNewValue As Integer)
    CboMotivo.ListIndex = vNewValue - 1
End Property

Public Property Get NombreMotivo() As String
    NombreMotivo = CboMotivo.Text
End Property

Public Property Get Holograma() As String
    Holograma = TxtHolograma.Text
End Property

Public Property Let Holograma(ByVal vNewValue As String)
    TxtHolograma.Text = vNewValue
End Property

Public Property Let CodigoDispensa(ByVal vNewValue As Double)
    TxtHolograma.Tag = vNewValue
End Property
Public Property Get CodigoDispensa() As Double
    CodigoDispensa = CDbl(0 & TxtHolograma.Tag)
End Property


Public Property Get CodigoCausa() As Integer
    CodigoCausa = Val(ImgCausa.Tag)
End Property

Public Property Let CodigoCausa(ByVal vNewValue As Integer)
    ImgCausa.Tag = vNewValue
    If vNewValue = 0 Then
       ImgCausa.ToolTipText = ""
    End If
End Property


Public Property Let NombreCausa(ByVal vNewValue As String)
    ImgCausa.ToolTipText = vNewValue
End Property

Public Property Get ActivaProceso() As Byte
    ActivaProceso = ChkEleccion.Value
End Property

Public Property Let ActivaProceso(ByVal vNewValue As Byte)
     ChkEleccion.Value = vNewValue
End Property



Private Sub CboMotivo_Click()
   If TxtHolograma.Visible = True Then TxtHolograma.SetFocus
End Sub

Private Sub ChkEleccion_Click()

  RaiseEvent OpcionClick
  Dim varColorCaracter As Long, varColorFondo As Long, Habilitado As Boolean
  If EstadoActualizacion = 1 Then
     varColorCaracter = &HFF0000
     varColorFondo = &HFFFFC0
    ElseIf EstadoActualizacion = 2 Then
     varColorCaracter = &HFF&
     varColorFondo = &HC0C0FF
  End If
  If EstadoActualizacion = 1 Then
     CboMotivo.Locked = Not CBool(ChkEleccion.Value)
    ElseIf EstadoActualizacion = 2 Then
     CboMotivo.Locked = True
  End If
  
  ImgCausa.Enabled = CBool(ChkEleccion.Value)
  TxtHolograma.Locked = Not CBool(ChkEleccion.Value)
    
  If ChkEleccion.Value = 0 Then
     ChkEleccion.ForeColor = &H0&
     CboMotivo.ForeColor = &H0&
     CboMotivo.BackColor = &HFFFFFF
     CboMotivo.ListIndex = 0
     TxtHolograma.ForeColor = &H0&
     TxtHolograma.BackColor = &HFFFFFF
     TxtHolograma.Text = ""
    ElseIf ChkEleccion.Value = 1 Then
     ChkEleccion.ForeColor = varColorCaracter
     CboMotivo.ForeColor = varColorCaracter
     CboMotivo.BackColor = varColorFondo
     TxtHolograma.ForeColor = varColorCaracter
     TxtHolograma.BackColor = varColorFondo
     TxtHolograma.SetFocus
  End If
  
End Sub

Private Sub ImgCausa_Click()
  
  RaiseEvent CausaClick
  
End Sub
Public Property Get Enabled() As Boolean
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal New_Enabled As Boolean)
    UserControl.Enabled() = New_Enabled
    PropertyChanged "Enabled"
End Property

Private Sub UserControl_Initialize()
    CboMotivo.AddItem "Sufragio"
    CboMotivo.ItemData(CboMotivo.NewIndex) = 1
    CboMotivo.AddItem "Instalación"
    CboMotivo.ItemData(CboMotivo.NewIndex) = 2
    CboMotivo.AddItem "Sufragio e Instalación"
    CboMotivo.ItemData(CboMotivo.NewIndex) = 3
    CboMotivo.ListIndex = 0
End Sub
