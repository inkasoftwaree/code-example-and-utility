VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form FrmConfiguracion 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuración"
   ClientHeight    =   5250
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7350
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmConfiguracion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   7350
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraBotones 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1140
      Left            =   75
      TabIndex        =   17
      Top             =   4050
      Width           =   7215
      Begin VB.CommandButton CmdSale 
         Appearance      =   0  'Flat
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
         Left            =   6375
         Picture         =   "FrmConfiguracion.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   22
         ToolTipText     =   "Salir"
         Top             =   75
         Width           =   800
      End
      Begin VB.CommandButton CmdGraba 
         Appearance      =   0  'Flat
         Caption         =   "&Grabar"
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
         Left            =   75
         Picture         =   "FrmConfiguracion.frx":1CD6
         Style           =   1  'Graphical
         TabIndex        =   18
         Tag             =   "Graba"
         ToolTipText     =   "Grabar"
         Top             =   70
         Width           =   800
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3915
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   6906
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Entidad"
      TabPicture(0)   =   "FrmConfiguracion.frx":39A0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label12"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label14"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label15"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label16"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "TxtWeb"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "TxtEmail"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "TxtFax"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "TxtTelefono2"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "TxtRazon"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "TxtDireccion"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "TxtTelefono1"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).ControlCount=   14
      TabCaption(1)   =   "Configuración"
      TabPicture(1)   =   "FrmConfiguracion.frx":39BC
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).Control(1)=   "Txtsmtp"
      Tab(1).Control(2)=   "Label13"
      Tab(1).ControlCount=   3
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   -74850
         TabIndex        =   19
         Top             =   1275
         Width           =   1590
         Begin VB.OptionButton optClave 
            Caption         =   "Sin Clave"
            Height          =   240
            Index           =   1
            Left            =   75
            TabIndex        =   21
            Top             =   450
            Width           =   1290
         End
         Begin VB.OptionButton optClave 
            Caption         =   "Con Clave"
            Height          =   315
            Index           =   0
            Left            =   75
            TabIndex        =   20
            Top             =   150
            Value           =   -1  'True
            Width           =   1365
         End
      End
      Begin VB.TextBox Txtsmtp 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   -74850
         MaxLength       =   200
         TabIndex        =   15
         Tag             =   "Dato"
         Top             =   765
         Width           =   2355
      End
      Begin VB.TextBox TxtTelefono1 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   150
         MaxLength       =   15
         TabIndex        =   7
         Tag             =   "Dato"
         Top             =   2400
         Width           =   1995
      End
      Begin VB.TextBox TxtDireccion 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   150
         MaxLength       =   250
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   1635
         Width           =   6945
      End
      Begin VB.TextBox TxtRazon 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   150
         MaxLength       =   200
         TabIndex        =   5
         Tag             =   "Dato"
         Top             =   900
         Width           =   6975
      End
      Begin VB.TextBox TxtTelefono2 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   2175
         MaxLength       =   15
         TabIndex        =   4
         Tag             =   "Dato"
         Top             =   2400
         Width           =   1995
      End
      Begin VB.TextBox TxtFax 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   4200
         MaxLength       =   15
         TabIndex        =   3
         Tag             =   "Dato"
         Top             =   2400
         Width           =   2070
      End
      Begin VB.TextBox TxtEmail 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1050
         MaxLength       =   150
         TabIndex        =   2
         Tag             =   "Dato"
         Top             =   2940
         Width           =   5985
      End
      Begin VB.TextBox TxtWeb 
         BackColor       =   &H00000040&
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1050
         MaxLength       =   200
         TabIndex        =   1
         Tag             =   "Dato"
         Top             =   3390
         Width           =   5985
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SMTP"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   -74850
         TabIndex        =   16
         Tag             =   "No"
         Top             =   525
         Width           =   555
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Web"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   14
         Tag             =   "No"
         Top             =   3465
         Width           =   435
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Organización"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   13
         Tag             =   "No"
         Top             =   600
         Width           =   1260
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Direccion"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   12
         Tag             =   "No"
         Top             =   1395
         Width           =   900
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 1"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   165
         TabIndex        =   11
         Tag             =   "No"
         Top             =   2115
         Width           =   1050
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefono 2"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   2175
         TabIndex        =   10
         Tag             =   "No"
         Top             =   2115
         Width           =   1050
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fax"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   4200
         TabIndex        =   9
         Tag             =   "No"
         Top             =   2100
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "E-m@il"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   165
         TabIndex        =   8
         Tag             =   "No"
         Top             =   3045
         Width           =   675
      End
   End
End
Attribute VB_Name = "FrmConfiguracion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String
Dim objFunciones As ClsFunciones

Private Modificado As Boolean

Private Sub CmdGraba_Click()
    Dim objConexion As ClsConexion
    Set objConexion = New ClsConexion
    objConexion.Actualizacion ("Delete From Entidad")
    strSql = "INSERT INTO Entidad (NOMBRE, DIRECCION, TELEFONO1, TELEFONO2, " & _
    "FAX, EMAIL, WEB, clave,  smtp) " & _
    "VALUES('?','?','?','?','?','?','?','?','?') "
    strSql = objFunciones.Parametros(strSql, Trim$(TxtRazon.Text), _
    Trim$(TxtDireccion.Text), _
    Trim$(TxtTelefono1.Text), _
    Trim$(TxtTelefono2.Text), _
    Trim$(TxtFax.Text), _
    Trim$(txtEmail.Text), _
    Trim$(TxtWeb.Text), _
    IIf(optClave(0).Value = True, "1", "0"), _
    Trim$(Txtsmtp.Text))
    
    objConexion.Actualizacion (strSql)
    
    Dim ObjSeguridad As clsSeguridad
    Set ObjSeguridad = New clsSeguridad
    ObjSeguridad.Ratios
    Set ObjSeguridad = Nothing
    Set objConexion = Nothing
    Modificado = False
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set FrmConfiguracion = Nothing
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    Set objFunciones = New ClsFunciones
    
    objFunciones.ActualizaObjeto Me, True, True
    objFunciones.QuitarMenuFormulario Me.hwnd
    CmdSale.Enabled = True
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    Set Rs = New ADODB.Recordset
    
    Set Rs = objConexion.Consulta("SELECT * FROM Entidad")
    If Rs.RecordCount <> 0 Then
        TxtRazon.Text = "" & Rs!Nombre
        TxtDireccion.Text = "" & Rs!Direccion
        TxtTelefono1.Text = "" & Rs!TELEFONO1
        TxtTelefono2.Text = "" & Rs!TELEFONO2
        TxtFax.Text = "" & Rs!fax
        txtEmail.Text = "" & Rs!Email
        TxtWeb.Text = "" & Rs!Web
        Txtsmtp.Text = "" & Rs!SMTP
        
        If Rs!Clave = True Then
            optClave(0).Value = True
        Else
            optClave(1).Value = True
        End If
        
    End If
    
    Set objConexion = Nothing
    Set Rs = Nothing
    Modificado = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If Modificado = True Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            CmdGraba_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    
End Sub

Private Sub TxtDireccion_Change()
    Modificado = True
End Sub

Private Sub TxtEmail_Change()
    Modificado = True
End Sub

Private Sub TxtFax_Change()
    Modificado = True
End Sub

Private Sub TxtRazon_Change()
    Modificado = True
End Sub




Private Sub TxtTelefono1_Change()
    Modificado = True
End Sub



Private Sub TxtTelefono2_Change()
    Modificado = True
End Sub


Private Sub TxtWeb_Change()
    Modificado = True
End Sub



