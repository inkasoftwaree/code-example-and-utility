VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form FrmClave 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1935
   ClientLeft      =   45
   ClientTop       =   90
   ClientWidth     =   6750
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1935
   ScaleWidth      =   6750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin InetCtlsObjects.Inet Inet1 
      Left            =   5160
      Top             =   2040
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin VB.Frame fraCambio 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   0
      TabIndex        =   8
      Top             =   1920
      Visible         =   0   'False
      Width           =   4155
      Begin VB.TextBox TxtClaveNueva 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   2085
         MaxLength       =   100
         PasswordChar    =   "*"
         TabIndex        =   10
         Tag             =   "Dato"
         Top             =   135
         Width           =   2000
      End
      Begin VB.TextBox TxtClaveNuevaConfirma 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   2085
         MaxLength       =   100
         PasswordChar    =   "*"
         TabIndex        =   9
         Tag             =   "Dato"
         Top             =   615
         Width           =   2000
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Clave Nueva"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   135
         TabIndex        =   12
         Tag             =   "No"
         Top             =   150
         Width           =   1530
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Confirma Clave"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   204
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   135
         TabIndex        =   11
         Tag             =   "No"
         Top             =   555
         Width           =   1860
      End
   End
   Begin VB.TextBox TxtClave 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2070
      MaxLength       =   20
      PasswordChar    =   "*"
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1215
      Width           =   2000
   End
   Begin VB.TextBox TxtUsuario 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2070
      MaxLength       =   100
      TabIndex        =   1
      Tag             =   "Dato"
      Top             =   765
      Width           =   1995
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   4680
      TabIndex        =   4
      Top             =   765
      Width           =   2670
      _ExtentX        =   4710
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "acepto"
            Object.ToolTipText     =   "Aceptar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "cambia"
            Object.ToolTipText     =   "Cambiar contraseña"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Key             =   "cancela"
            Object.ToolTipText     =   "Cancelar"
         EndProperty
      EndProperty
      MouseIcon       =   "FrmClave.frx":0000
   End
   Begin SIPROCURA.cCbo cbo 
      Height          =   465
      Left            =   900
      TabIndex        =   6
      Top             =   4860
      Width           =   7080
      _ExtentX        =   12488
      _ExtentY        =   820
      BackColor       =   16777215
      ForeColor       =   0
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin SIPROCURA.cEtiqueta cEtiqueta 
      Height          =   600
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6720
      _ExtentX        =   11853
      _ExtentY        =   1058
      Titulo          =   "SIPROCURA"
      BeginProperty Fuente {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lbl_estado 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   0
      TabIndex        =   13
      Top             =   1680
      Width           =   6735
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Escoja tipo de secion"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   900
      TabIndex        =   7
      Tag             =   "No"
      Top             =   4500
      Width           =   2625
   End
   Begin VB.Image Image1 
      Height          =   720
      Left            =   45
      Picture         =   "FrmClave.frx":1CDA
      Top             =   720
      Width           =   720
   End
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cla&ve"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   900
      TabIndex        =   2
      Tag             =   "No"
      Top             =   1215
      Width           =   675
   End
   Begin VB.Label Label8 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "&Usuario"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   945
      TabIndex        =   0
      Tag             =   "No"
      Top             =   765
      Width           =   930
   End
End
Attribute VB_Name = "FrmClave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const intAltoFormulario As Integer = 2025
'Private Declare Function CreateFont Lib "gdi32" Alias "CreateFontA" (ByVal font_height As Long, '   ByVal font_width As Long, '   ByVal escapement As Long, '   ByVal orientation As Long, '   ByVal weight As Long, '   ByVal italic As Long, '   ByVal underscore As Long, '   ByVal strikeout As Long, '   ByVal character_set As Long, '   ByVal output_precision As Long, '   ByVal clipping_precision As Long, '   ByVal quality As Long, '   ByVal pitch_and_family As Long, '   ByVal face_name As String) As Long

Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "acepto":
        Acepto
    Case "cambia":
        Me.Height = 2850
        fraCambio.Visible = True
    Case "cancela":
        Me.Height = intAltoFormulario
        fraCambio.Visible = False
    Case "sale"
        Unload Me
        End
    End Select
End Sub

Private Sub Acepto()
    
    If Trim(TxtUsuario.Text) = "" Then
     MsgBox ("Ingrese Usuario ")
     Exit Sub
    End If
    If Trim(TxtClave.Text) = "" Then
     MsgBox ("Ingrese Clave ")
     Exit Sub
    End If
    
 Dim tx_web_xml As String
 tx_web_xml = _
  "<?xml version=""1.0"" encoding=""utf-8""?>" & _
    "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & _
     "<soap:Header>" & _
        "<Encabezado xmlns=""http://tempuri.org/WS/ActiveDirectory"">" & _
          "<usuario>string</usuario>" & _
          "<clave>string</clave>" & _
        "</Encabezado>" & _
      "</soap:Header>" & _
       "<soap:Body>" & _
        "<Autentificar_x0020_Usuario xmlns=""http://tempuri.org/WS/ActiveDirectory"">" & _
          "<tx_usuario>string</tx_usuario>" & _
          "<tx_clave>string</tx_clave>" & _
        "</Autentificar_x0020_Usuario>" & _
      "</soap:Body>" & _
    "</soap:Envelope>"
    
        
    Dim parser As DOMDocument
    Set parser = New DOMDocument
    'cargar el código SOAP
    parser.loadXML tx_web_xml
    ' Indicar los parámetro a enviar
    parser.SelectSingleNode("/soap:Envelope/soap:Header/Encabezado/usuario").Text = "p0Fd9M71M78="
    parser.SelectSingleNode("/soap:Envelope/soap:Header/Encabezado/clave").Text = "c7lANyp+u9xT1GNp7QHhfQ=="
    
    parser.SelectSingleNode("/soap:Envelope/soap:Body/Autentificar_x0020_Usuario/tx_usuario").Text = TxtUsuario.Text
    parser.SelectSingleNode("/soap:Envelope/soap:Body/Autentificar_x0020_Usuario/tx_clave").Text = TxtClave.Text
    ' Mostrar el código XML enviado al servicio Web
    Dim tx_xml_response As String
    tx_xml_response = parser.XML
    'Usar el control Inet para realizar la operación HTTP POST
    Inet1.Execute "http://SRVAPP3/WSad2/ActiveDirectory.asmx", "POST", parser.XML, "Content-Type: text/xml; charset=utf-8" & vbCrLf & "SOAPAction: http://tempuri.org/WS/ActiveDirectory/Autentificar+Usuario"
    
End Sub






Private Sub Form_Activate()
    If Me.Visible = True Then TxtUsuario.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{tab}":  KeyAscii = 0
End Sub

Private Sub Form_Load()
    
    If App.PrevInstance Then
        MsgBox "La aplicación ya está abierta"
        End
    End If
    Me.Height = intAltoFormulario
    cEtiqueta.Titulo = "SIPROCURA"
    Barra.ImageList = FrmDibujos.Image48
    Barra.Buttons("acepto").Image = "acepto"
    Barra.Buttons("cambia").Image = "otrallave"
    Barra.Buttons("sale").Image = "sale"
    Barra.Buttons("cancela").Image = "cancela"
    
    Dim ObjFunciones As New ClsFunciones
    Call ObjFunciones.QuitarMenuFormulario(Me.hwnd)
    
End Sub


Private Sub Inet1_StateChanged(ByVal State As Integer)
   'If (State = 12) Then ' icResponseCompleted = 12'If (State = icResponseCompleted) Then ' icResponseCompleted = 12
    Select Case State
      
        Case icResponseCompleted
        
        
        Dim tx_xml_result As String
        ' Leer los datos devueltos por el servidor
        tx_xml_result = Inet1.GetChunk(4096)
               
        ' Poner los datos en el analizador de XML
        Dim parser As DOMDocument
        Set parser = New DOMDocument
        parser.loadXML tx_xml_result
        '
        On Error Resume Next
         
        If Err.Number > 0 Then
           MsgBox ("Error en el Servicio Web")
           Exit Sub
        End If
        
        Dim tx_Result As String
        tx_Result = parser.SelectSingleNode("/soap:Envelope/soap:Body/Autentificar_x0020_UsuarioResponse/Autentificar_x0020_UsuarioResult").Text
      
   
         ' If fraCambio.Visible = False Then
   
   If tx_Result = "1" Then
                 Dim ObjSeguridad As New clsSeguridad
                Set ObjSeguridad = New clsSeguridad
               
                    If ObjSeguridad.Usuario(TxtUsuario.Text, TxtClave.Text) = True Then
                        ObjSeguridad.RefrescaRatios TUsuario.Codigo
                        Unload Me
                        Set FrmClave = Nothing
                        FrmTipo.Show
                    Else
                        TxtClave.Text = ""
                        TxtUsuario.SetFocus
                    End If
                    
                    '****************Cambia Clave*****************************
            '    ElseIf fraCambio.Visible = True Then
            '        If ObjSeguridad.Usuario(Trim(TxtUsuario.Text), Trim(TxtClave.Text), True, Trim(TxtClaveNueva.Text), Trim(TxtClaveNuevaConfirma.Text)) = True Then
            '            Me.Height = intAltoFormulario
            '            fraCambio.Visible = False
            '
            '            TxtUsuario.Text = ""
            '            TxtClave.Text = ""
            '            TxtClaveNueva.Text = ""
            '            TxtClaveNuevaConfirma.Text = ""
            '        End If
            '    End If
                Set ObjSeguridad = Nothing
                  
                   
      
            ElseIf tx_Result = "2" Then
                MsgBox ("Usuario no existe")
            ElseIf tx_Result = "3" Then
                MsgBox ("Usuario Inactivo")
            ElseIf tx_Result = "4" Then
                MsgBox ("Cuenta bloqueada")
            ElseIf tx_Result = "5" Then
                MsgBox ("Cuenta expirada")
            ElseIf tx_Result = "6" Then
                MsgBox ("Clave incorrecta")
            ElseIf tx_Result = "7" Then
                MsgBox ("Error desconocido")
   End If
   
    Case 0: Mostrar_Estado_Servico_Web " Nothing "
        Case 1: Mostrar_Estado_Servico_Web " Resolviendo Host "
        Case 2: Mostrar_Estado_Servico_Web " Host Resuelto "
        Case 3: Mostrar_Estado_Servico_Web " ..Conectando a: " & Inet1.url
        Case 4: Mostrar_Estado_Servico_Web ".. Conectado a " & Inet1.url
        Case 5: Mostrar_Estado_Servico_Web " Petición"
        Case 6: Mostrar_Estado_Servico_Web " ..enviando petición"
        Case 7: Mostrar_Estado_Servico_Web " Recibiendo Respuesta "
        Case 8: Mostrar_Estado_Servico_Web " Respuesta recibida "
        Case 9: Mostrar_Estado_Servico_Web " ..Desconectando "
        Case 10: Mostrar_Estado_Servico_Web " Estado : Desconectado"
        Case 11: Mostrar_Estado_Servico_Web " Error: " & Inet1.ResponseInfo
        Case Else: Mostrar_Estado_Servico_Web " Estado -> " & Format$(State)
       End Select
End Sub
Private Sub Mostrar_Estado_Servico_Web(tx_estado)
lbl_estado.Caption = tx_estado
End Sub

Private Sub TxtClave_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If fraCambio.Visible = False Then
            Acepto
        End If
    End If
End Sub


