VERSION 5.00
Begin VB.Form FrmClave 
   BackColor       =   &H00808080&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Usuario"
   ClientHeight    =   975
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6045
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmClave.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmClave.frx":000C
   ScaleHeight     =   975
   ScaleWidth      =   6045
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "&Sale"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   5400
      Picture         =   "FrmClave.frx":1656
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Salir del Formulario"
      Top             =   75
      Width           =   600
   End
   Begin VB.CommandButton CmdRevertir 
      Appearance      =   0  'Flat
      Caption         =   "&Cance"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   800
      Left            =   4050
      Picture         =   "FrmClave.frx":1F20
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancelar operacion"
      Top             =   1050
      Width           =   600
   End
   Begin VB.TextBox TxtClaveNuevaConfirma 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1950
      MaxLength       =   100
      PasswordChar    =   "*"
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   1485
      Width           =   2000
   End
   Begin VB.CommandButton CmdCambiar 
      Appearance      =   0  'Flat
      Caption         =   "Ca&mb"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   4725
      Picture         =   "FrmClave.frx":3182
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Cambiar Contraseña"
      Top             =   75
      Width           =   600
   End
   Begin VB.TextBox TxtClaveNueva 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1950
      MaxLength       =   100
      PasswordChar    =   "*"
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   1035
      Width           =   2000
   End
   Begin VB.TextBox TxtClave 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   1950
      MaxLength       =   20
      PasswordChar    =   "*"
      TabIndex        =   3
      Tag             =   "Dato"
      Text            =   "administrador"
      Top             =   525
      Width           =   1950
   End
   Begin VB.TextBox txtUsuario 
      BackColor       =   &H00000040&
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1980
      MaxLength       =   50
      TabIndex        =   1
      Tag             =   "Dato"
      Text            =   "Administrador"
      Top             =   75
      Width           =   1935
   End
   Begin VB.CommandButton CmdAceptar 
      Appearance      =   0  'Flat
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   4050
      Picture         =   "FrmClave.frx":3A4C
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Aceptar"
      Top             =   75
      Width           =   600
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Confirma Clave"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   6
      Tag             =   "No"
      Top             =   1560
      Width           =   1425
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Nueva"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   4
      Tag             =   "No"
      Top             =   1110
      Width           =   1185
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cla&ve"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1200
      TabIndex        =   2
      Tag             =   "No"
      Top             =   600
      Width           =   540
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Usuario"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1200
      TabIndex        =   0
      Tag             =   "No"
      Top             =   150
      Width           =   720
   End
End
Attribute VB_Name = "FrmClave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ObjSeguridad As clsSeguridad

Private Sub CmdAceptar_Click()
    
    Dim ObjSeguridad As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    
    If Me.Height <= 2230 Then
        If ObjSeguridad.Usuario(True, Trim(txtUsuario.Text), Trim(txtClave.Text)) = True Then
            '        objSeguridad.Defecto
            Unload Me
            Set FrmClave = Nothing
            FrmPrincipal.ActualizarDocumentos
        Else
        
            txtClave.Text = ""
            txtUsuario.SetFocus
            
        End If
        '****************Cambia Clave*****************************
    ElseIf Me.Height >= 2600 Then
        
        If ObjSeguridad.Usuario(True, Trim(txtUsuario.Text), Trim(txtClave.Text), True, Trim(TxtClaveNueva.Text), Trim(TxtClaveNuevaConfirma.Text)) = True Then
            Me.Height = 1380
            txtUsuario.Text = ""
            txtClave.Text = ""
            TxtClaveNueva.Text = ""
            TxtClaveNuevaConfirma.Text = ""
            
        End If
        
    End If
    
    Set ObjSeguridad = Nothing
    
    
    
    
End Sub

Private Sub CmdCambiar_Click()
    Me.Height = 2350
End Sub

Private Sub CmdRevertir_Click()
    Me.Height = 1380
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    End
End Sub



Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub TxtClave_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If Me.Height <= 1400 Then
            CmdAceptar_Click
        End If
    End If
End Sub

