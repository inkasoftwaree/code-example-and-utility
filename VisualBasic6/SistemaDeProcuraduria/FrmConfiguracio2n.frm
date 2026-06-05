VERSION 5.00
Begin VB.Form FrmConfiguraciond 
   BackColor       =   &H8000000B&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuración"
   ClientHeight    =   7605
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7710
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmConfiguracio2n.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   7710
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtTelefono1 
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
      Height          =   390
      Left            =   60
      MaxLength       =   12
      TabIndex        =   10
      Tag             =   "Dato"
      Top             =   2175
      Width           =   1365
   End
   Begin VB.TextBox TxtDireccion 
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
      Height          =   390
      Left            =   60
      MaxLength       =   200
      TabIndex        =   9
      Tag             =   "Dato"
      Top             =   1425
      Width           =   4485
   End
   Begin VB.TextBox TxtTitulo 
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
      Height          =   840
      Left            =   60
      MaxLength       =   200
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Tag             =   "Dato"
      Top             =   300
      Width           =   4575
   End
   Begin VB.TextBox TxtTelefono2 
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
      Height          =   390
      Left            =   1485
      MaxLength       =   12
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   2175
      Width           =   1455
   End
   Begin VB.TextBox TxtFax 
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
      Height          =   390
      Left            =   3000
      MaxLength       =   12
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   2175
      Width           =   1515
   End
   Begin VB.TextBox TxtEmail 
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
      Height          =   390
      Left            =   795
      MaxLength       =   30
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   2625
      Width           =   3705
   End
   Begin VB.TextBox TxtWeb 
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
      Height          =   390
      Left            =   795
      MaxLength       =   100
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   3075
      Width           =   3705
   End
   Begin VB.OptionButton OptVerificaClave 
      BackColor       =   &H8000000B&
      Caption         =   "Ingresar con Clave"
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
      Height          =   285
      Index           =   1
      Left            =   75
      TabIndex        =   3
      Top             =   3900
      Width           =   4455
   End
   Begin VB.CommandButton CmdGrabar 
      Appearance      =   0  'Flat
      Caption         =   "&Grabar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   90
      Picture         =   "FrmConfiguracio2n.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Graba"
      ToolTipText     =   "Grabar"
      Top             =   5220
      Width           =   800
   End
   Begin VB.CommandButton CmdSalir 
      Appearance      =   0  'Flat
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1000
      Left            =   945
      Picture         =   "FrmConfiguracio2n.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir"
      Top             =   5220
      Width           =   800
   End
   Begin VB.OptionButton OptVerificaClave 
      BackColor       =   &H8000000B&
      Caption         =   "Ingresar sin Clave"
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
      Height          =   285
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   3600
      Value           =   -1  'True
      Width           =   4485
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Campos que muestra el Reporte"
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
      Height          =   240
      Left            =   1875
      TabIndex        =   18
      Tag             =   "No"
      Top             =   75
      Width           =   2775
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Web"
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
      Height          =   240
      Left            =   60
      TabIndex        =   17
      Tag             =   "No"
      Top             =   3150
      Width           =   390
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Titulo del Reporte"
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
      Height          =   240
      Left            =   60
      TabIndex        =   16
      Tag             =   "No"
      Top             =   60
      Width           =   1530
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Direccion"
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
      Height          =   240
      Left            =   60
      TabIndex        =   15
      Tag             =   "No"
      Top             =   1200
      Width           =   780
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono 1"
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
      Height          =   240
      Left            =   75
      TabIndex        =   14
      Tag             =   "No"
      Top             =   1875
      Width           =   915
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono 2"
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
      Height          =   240
      Left            =   1485
      TabIndex        =   13
      Tag             =   "No"
      Top             =   1875
      Width           =   915
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fax"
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
      Height          =   240
      Left            =   3000
      TabIndex        =   12
      Tag             =   "No"
      Top             =   1860
      Width           =   300
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-m@il"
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
      Height          =   240
      Left            =   75
      TabIndex        =   11
      Tag             =   "No"
      Top             =   2730
      Width           =   615
   End
End
Attribute VB_Name = "FrmConfiguraciond"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Rs As ADODB.Recordset
'VARIABLES GLOBALES
Private Bandera As Integer
Private Criterio As String

Private Modificado As Boolean
Private objFunciones As New ClsFunciones

Private Sub CmdGrabar_Click()
    Dim Z As New ClsAccion, objConexiones As New ClsConexion, varResultado As Integer
    
    varResultado = objConexiones.Actualizacion("DELETE FROM Configuracion")
    
    Z.Accion("Configuracion") = graba
    Z.Variable(Caracter, "titulo") = TxtTitulo
    Z.Variable(Caracter, "direccion") = TxtDireccion
    Z.Variable(Caracter, "telefono1") = TxtTelefono1
    Z.Variable(Caracter, "telefono2") = TxtTelefono2
    Z.Variable(Caracter, "fax") = TxtFax
    Z.Variable(Caracter, "email") = TxtEmail
    Z.Variable(Caracter, "web") = TxtWeb
    Z.Variable(Numerico, "clave") = OptVerificaClave
    
    Z.Variable(Dato, "c1") = IIf(LstCampo.Selected(0) = True, "1", "0")
    Z.Variable(Dato, "c2") = IIf(LstCampo.Selected(1) = True, "1", "0")
    Z.Variable(Dato, "c3") = IIf(LstCampo.Selected(2) = True, "1", "0")
    Z.Variable(Dato, "c4") = IIf(LstCampo.Selected(3) = True, "1", "0")
    Z.Variable(Dato, "c5") = IIf(LstCampo.Selected(4) = True, "1", "0")
    Z.Variable(Dato, "c6") = IIf(LstCampo.Selected(5) = True, "1", "0")
    Z.Variable(Dato, "c7") = IIf(LstCampo.Selected(6) = True, "1", "0")
    Z.Variable(Dato, "c8") = IIf(LstCampo.Selected(7) = True, "1", "0")
    Z.Variable(Dato, "c9") = IIf(LstCampo.Selected(8) = True, "1", "0")
    Z.Variable(Dato, "c10") = IIf(LstCampo.Selected(9) = True, "1", "0")
    Z.Variable(Dato, "c11") = IIf(LstCampo.Selected(10) = True, "1", "0")
    Z.Variable(Dato, "c12") = IIf(LstCampo.Selected(11) = True, "1", "0")
    Z.Variable(Dato, "c13") = IIf(LstCampo.Selected(12) = True, "1", "0")
    Z.Variable(Dato, "c14") = IIf(LstCampo.Selected(13) = True, "1", "0")
    Z.Variable(Dato, "c15") = IIf(LstCampo.Selected(14) = True, "1", "0")
    Z.Variable(Dato, "c16") = IIf(LstCampo.Selected(15) = True, "1", "0")
    Z.Variable(Dato, "c17") = IIf(LstCampo.Selected(16) = True, "1", "0")
    Z.Variable(Dato, "c18") = IIf(LstCampo.Selected(17) = True, "1", "0")
    
    Z.Ejecuta
    
    Dim ObjSeguridad As New clsSeguridad
    Call ObjSeguridad.ActualizaParametros
    
    Modificado = False
    Unload Me
    Set frmConfiguracion = Nothing
End Sub

Private Sub CmdSalir_Click()
    Unload Me
    Set frmConfiguracion = Nothing
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    
    LstCampo.AddItem "Fecha"
    LstCampo.AddItem "Expediente"
    LstCampo.AddItem "Legajo"
    LstCampo.AddItem "Materia"
    LstCampo.AddItem "Demandante"
    LstCampo.AddItem "Demandado"
    LstCampo.AddItem "Parte Civil"
    LstCampo.AddItem "Naturaleza" '9
    LstCampo.AddItem "Proceso"
    LstCampo.AddItem "Fízcalia"
    LstCampo.AddItem "Juzgado" '10
    LstCampo.AddItem "Región"
    LstCampo.AddItem "Provincia"
    LstCampo.AddItem "Distrito"
    LstCampo.AddItem "Detalle"
    LstCampo.AddItem "Estado"
    LstCampo.AddItem "Monto"
    LstCampo.AddItem "Sala"
    
    CmdSalir.Enabled = True
    Dim Rs As New ADODB.Recordset, objConexiones As New ClsConexion
    
    Set Rs = objConexiones.Consulta("SELECT * FROM Configuracion")
    If Rs.RecordCount <> 0 Then
        
        TxtTitulo.Text = "" & Rs!Titulo
        TxtDireccion.Text = "" & Rs!Direccion
        TxtTelefono1.Text = "" & Rs!TELEFONO1
        TxtTelefono2.Text = "" & Rs!TELEFONO2
        TxtFax.Text = "" & Rs!FAX
        TxtEmail.Text = "" & Rs!Email
        TxtWeb.Text = "" & Rs!Web
        If Not IsNull(Rs!clave) Then
            If Rs!clave = True Then
                OptVerificaClave(1).Value = True
            Else
                OptVerificaClave(0).Value = True
            End If
        End If
        Modificado = False
        
        If Rs!c1 = True Then LstCampo.Selected(0) = True
        If Rs!c2 = True Then LstCampo.Selected(1) = True
        If Rs!c3 = True Then LstCampo.Selected(2) = True
        If Rs!c4 = True Then LstCampo.Selected(3) = True
        If Rs!c5 = True Then LstCampo.Selected(4) = True
        If Rs!c6 = True Then LstCampo.Selected(5) = True
        If Rs!c7 = True Then LstCampo.Selected(6) = True
        If Rs!c8 = True Then LstCampo.Selected(7) = True
        If Rs!c9 = True Then LstCampo.Selected(8) = True
        If Rs!c10 = True Then LstCampo.Selected(9) = True
        If Rs!c11 = True Then LstCampo.Selected(10) = True
        If Rs!c12 = True Then LstCampo.Selected(11) = True
        If Rs!c13 = True Then LstCampo.Selected(12) = True
        If Rs!c14 = True Then LstCampo.Selected(13) = True
        If Rs!c15 = True Then LstCampo.Selected(14) = True
        If Rs!c16 = True Then LstCampo.Selected(15) = True
        If Rs!c17 = True Then LstCampo.Selected(16) = True
        If Rs!c18 = True Then LstCampo.Selected(17) = True
    End If
    
    objFunciones.QuitarMenuFormulario (Me.hwnd)
    
    
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim Resp
    If Modificado = True Then
        Resp = MsgBox("¿Desea Guardar los Cambios?", vbYesNoCancel)
        If Resp = vbYes Then
            CmdGrabar_Click
        ElseIf Resp = vbCancel Then
            Cancel = True
            Exit Sub
        End If
    End If
    Set objFunciones = Nothing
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
Private Sub TxtTelefono1_Change()
    Modificado = True
End Sub
Private Sub TxtTelefono2_Change()
    Modificado = True
End Sub
Private Sub TxtWeb_Change()
    Modificado = True
End Sub
