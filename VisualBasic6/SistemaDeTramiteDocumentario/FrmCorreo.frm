VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form FrmCorreo 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Correo"
   ClientHeight    =   8670
   ClientLeft      =   150
   ClientTop       =   390
   ClientWidth     =   9465
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   9465
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer TimeOut 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   6300
      Top             =   6135
   End
   Begin VB.CommandButton Enviar 
      Appearance      =   0  'Flat
      Caption         =   "Enviar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   75
      TabIndex        =   10
      Top             =   6150
      Width           =   1815
   End
   Begin VB.TextBox MensajeEntrante 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1575
      Left            =   75
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   9
      Top             =   4455
      Width           =   6630
   End
   Begin VB.Timer Retardo 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   5850
      Top             =   6150
   End
   Begin VB.TextBox TxtMensajeSaliente 
      BackColor       =   &H00000040&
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
      Height          =   2055
      Left            =   60
      MaxLength       =   650
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   1995
      Width           =   6615
   End
   Begin VB.TextBox TxtAsunto 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   900
      MaxLength       =   200
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   855
      Width           =   5805
   End
   Begin VB.CommandButton CmdBorrar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6375
      Picture         =   "FrmCorreo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      Tag             =   "Dato"
      ToolTipText     =   "Borrar foto"
      Top             =   1335
      Width           =   330
   End
   Begin VB.CommandButton CmdAbrir 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6000
      Picture         =   "FrmCorreo.frx":038A
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "Dato"
      ToolTipText     =   "Abrir archivo para la foto"
      Top             =   1335
      Width           =   330
   End
   Begin VB.TextBox TxtAdjunto 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   1740
      Locked          =   -1  'True
      MaxLength       =   200
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1275
      Width           =   4185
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
      Left            =   6075
      Picture         =   "FrmCorreo.frx":0714
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Salir"
      Top             =   6075
      Width           =   600
   End
   Begin VB.CommandButton CmdAgrega 
      Appearance      =   0  'Flat
      Caption         =   "Agregar a mi lista"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4575
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   375
      Width           =   2115
   End
   Begin VB.ComboBox TxtPara 
      BackColor       =   &H00000040&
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
      Height          =   360
      Left            =   75
      TabIndex        =   0
      Top             =   375
      Width           =   3915
   End
   Begin MSWinsockLib.Winsock Sck 
      Left            =   5400
      Top             =   6150
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
      RemotePort      =   25
   End
   Begin ComctlLib.ProgressBar Progreso 
      Height          =   255
      Left            =   2700
      TabIndex        =   8
      Top             =   4155
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   1
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Asunto"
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
      TabIndex        =   16
      Top             =   975
      Width           =   690
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mensaje"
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
      TabIndex        =   15
      Top             =   1695
      Width           =   810
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Respuestas del servidor"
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
      TabIndex        =   14
      Top             =   4155
      Width           =   2340
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Para (Correo destinatario)"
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
      Left            =   150
      TabIndex        =   13
      Top             =   150
      Width           =   2580
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Archivo Adjunto"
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
      TabIndex        =   12
      Top             =   1395
      Width           =   1575
   End
   Begin VB.Label LblRuta 
      BackColor       =   &H00FFC0FF&
      Height          =   195
      Left            =   900
      TabIndex        =   11
      Top             =   1755
      Visible         =   0   'False
      Width           =   5835
   End
End
Attribute VB_Name = "FrmCorreo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Boundary As String
Dim InicioBoundary As String
Dim InicioBoundaryAnexo As String
Dim InicioAnexo As Integer

Dim RetardoDesconexion As Boolean
Dim MensajeSaliente As String

Dim Asunto As String
Dim Disco As String
Dim Directorio As String
Dim FicheroAnexo As String
Dim De As String
Dim Para As String
Dim SMTP As String
Dim AnexoVisible As Boolean
Dim HayAnexo As Boolean

Dim Paso As Integer
Dim Cadena As String
Dim NFich As String
Dim ConexionEstablecida As Boolean
Dim Cabecera(100) As String

Dim EnviandoMensaje As Boolean
Dim ContTotal As Long

Private Sub CmdAbrir_Click()
  FrmPrincipal.Cajacomun.ShowOpen
  
   
   LblRuta.Caption = FrmPrincipal.Cajacomun.FileName
   TxtAdjunto.Text = FrmPrincipal.Cajacomun.FileTitle

   
End Sub


Private Sub CmdAgrega_Click()

    Dim CORREO As String
    CORREO = Trim(TxtPara.Text)
     
    PConsulta 0, SQLParams("SELECT codigo FROM Correo WHERE correo = '?' AND idpersona = '?'", CORREO, Glo.IDUSUARIO)
    If RsC.RecordCount = 0 Then
    
    sSql = "INSERT INTO Correo (correo,idpersona) VALUES ('?','?') "
    PEjecuta SQLParams(sSql, CORREO, Glo.IDUSUARIO, CORREO)
   End If
   
   Call PLlenaRegistro
   TxtPara.Text = CORREO

End Sub

Private Sub CmdSalir_Click()
Unload Me
End Sub

Private Sub Enviar_Click()


'   If AnexoVisible Then
 '     Anexo.Caption = TextoAnexoCerrado
  '    Height = AlturaAnexoCerrado
   '   Cfg.AnexoVisible = False
   'Else
    '  Anexo.Caption = TextoAnexoAbierto
     ' Height = AlturaAnexoAbierto
      'Cfg.AnexoVisible = True
   'End If





   SMTP = Trim(FrmPrincipal.LblSMTP.Caption)
   De = Glo.USUARIO
   Para = TxtPara.Text
   FicheroAnexo = Trim(TxtAdjunto.Text)
   Asunto = Trim(TxtAsunto.Text)
   MensajeSaliente = TxtMensajeSaliente.Text
   



   ' Verifico que la configuracion esta completa
   If Trim(FrmPrincipal.LblSMTP) = "" Or Trim(Glo.USUARIO) = "" Or Trim(TxtPara.Text) = "" Then
      MsgBox ("Configuración incompleta")
   Else
      ' Inicializo el mensaje
      Cabecera(1) = "HELO Atawalabachala"
      Cabecera(2) = "MAIL FROM: <" & Glo.USUARIO & ">"
      Cabecera(3) = "RCPT TO: <" & Trim(TxtPara.Text) & ">"
      Cabecera(4) = "DATA"
      Cabecera(5) = "From: " & Glo.USUARIO
      Cabecera(6) = "To: " & Trim(TxtPara.Text)
      Cabecera(7) = "Subject: " & Trim(TxtAsunto.Text)
      Cabecera(8) = "DATE: "
      Cabecera(9) = "MIME-Version: 1.0"
      Cabecera(10) = "Content-Type: multipart/mixed;"
      Boundary = "----=_NextPart_000_0002_01BD22EE.C1291DA0"
      Cabecera(11) = Chr(9) & "boundary=""" & Boundary & """"
      Cabecera(12) = "X-Priority: 3"
      Cabecera(13) = "X-MSMail - Priority: Normal"
      Cabecera(14) = "X-MimeOLE: Producido por Jonatan Abregu Chalco V.1.0"
      Cabecera(15) = ""
      Cabecera(16) = "Esto es un mensaje multiparte en formato MIME"
      Cabecera(17) = ""
      Cabecera(18) = "--" & Boundary
      Cabecera(19) = "Content-Type: text/plain;"
      Cabecera(20) = Chr(9) & "charset=""x-user-defined"""
      Cabecera(21) = "Content-Transfer-Encoding: 8bit"
      Cabecera(22) = ""
      Cabecera(23) = TxtMensajeSaliente.Text
      Cabecera(24) = ""
      InicioBoundaryAnexo = 24
      Cabecera(25) = "--" & Boundary
      Cabecera(26) = "Content-Type: application/octet-stream;"
      Cabecera(27) = Chr(9) & "Name=""" & FicheroAnexo & """"
      Cabecera(28) = "Content-Disposition: attachment;"
      Cabecera(29) = Chr(9) & "filename=""" & FicheroAnexo & """"
      Cabecera(30) = "Content-Transfer-Encoding: base64"
      InicioAnexo = 30
      Cabecera(31) = ""
      ' Inicializo la ventana de entrada
      MensajeEntrante = ""
      ' Inicializo la barra de progreso
      Progreso.Value = 0
      If FicheroAnexo = "" Then
         Progreso.Max = 500
      Else
         Progreso.Max = FileLen(Trim(LblRuta.Caption)) * 1.4 + 500
      End If
      ' Inicializo el asunto y el mensaje saliente
      If MensajeSaliente = "" Then MensajeSaliente = "Sin Mensaje"
      If Asunto = "" Then Asunto = "Sin asunto"
      ' Anulo el boton de enviar
      Enviar.Enabled = False
      If Not ConexionEstablecida Then
         ' Si es la primera vez que envio un mensaje ,
         ' establezco la conexión.
         ' El mensaje se enviará en el evento "Connect"
         Sck.Protocol = sckTCPProtocol
         Sck.RemotePort = 25
         Sck.RemoteHost = SMTP
         Sck.Connect
      Else
         ' Si no es la primera vez, comienzo el envio del mensaje
         ' El resto del mensaje se enviará en el evento "SendComplete"
         ' NOTA: Me salto el comando HELO
         Paso = 2
         EnviarDatos (Cabecera(Paso) & vbCrLf)
         Progreso.Value = 10
      End If
   End If
End Sub

Private Sub Form_Load()
  



Call PLlenaRegistro


   ' Fichero de log
  '' Open App.Path & "\correo.log" For Append As #1
   ' Fichero de configuracion
  '' Open App.Path & "\correo.cfg" For Append As #2
  '' Close #2
  '' Open App.Path & "\correo.cfg" For Input As #2
  '' If EOF(2) Then
  ''    Close #2
      'Config.Show 1
 ''  Else
      'Input #2, Cfg.Disco, Cfg.Directorio, Cfg.FicheroAnexo, Cfg.AnexoVisible, Cfg.HayAnexo, Cfg.Smtp, Cfg.De, Cfg.Para
      'Close #2
 ''  End If
   
   'NFich = Cfg.Directorio
   'If Right(NFich, 1) = "\" Then
    '  NFich = Mid(NFich, 1, Len(NFich) - 1)
   'End If
   'NFich = NFich & "\" & Cfg.FicheroAnexo
   'ConexionEstablecida = False
End Sub

Private Sub Form_Terminate()
   Close #1
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Dim Resultado As Integer
   If Enviar.Enabled = False Then
      Resultado = MsgBox("¿Deseas cancelar el envio del mensaje?", vbYesNo)
      If Resultado = vbNo Then
         Cancel = -1
      Else
         'Sck.Close
         End
      End If
   End If
End Sub




Private Sub Sck_Connect()
   ConexionEstablecida = True
   Paso = 0
End Sub

Private Sub Sck_DataArrival(ByVal bytesTotal As Long)
   Dim S As String
   Dim C As String * 1
   If Enviar.Enabled = False Then
      ' leo los mensajes que me llegan desde el servidor SMTP.
      Sck.GetData S
      MensajeEntrante.Text = MensajeEntrante.Text & S
      ' Actualizo el fichero de log
       ''Print #1, "R: " & S;
      ' Inicializaciones varias
      ' Desactivo el timer para el control del TimeOut.
      TimeOut.Enabled = False
      ' Evaluo el mensaje del servidor SMTP
      C = Left(S, 1)
      If (C = 2 Or C = 3) Then
         Select Case Paso
            Case 0 To 900
               ' Envio la siguiente parte del mensaje
               Paso = Paso + 1
               Progreso.Value = Progreso.Value + 10
               EnviarDatos (Cabecera(Paso) & vbCrLf)
            Case 998, 999
               ' Esta es la respuesta al comando "."
               ' Espero un poco antes de desconectar
               Retardo.Enabled = True
               TimeOut.Enabled = False
               Progreso.Value = Progreso.Max
         End Select
      Else
         Paso = 999
         'Progreso.Value = Progreso.Value + 10
         EnviarDatos ("RSET" & vbCrLf)
      End If
   End If
End Sub

Private Sub Sck_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
   TimeOut.Enabled = False
   EnviarDatos ("RSET" & vbCrLf)
   MsgBox "(" & Number & ") " & Description
   'Sck.Close
   Enviar.Enabled = True
End Sub

Private Sub Sck_SendComplete()
   Dim Caracter As String * 1
   Dim Trio(3) As Integer
   Dim Cont As Integer
   Dim ContLinea As Integer
   Dim Cuatro(4) As Integer
   Dim Pos As Long
   Dim Salir As Boolean
   Dim Base64 As String
   
   Base64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
   ' Desactivo el timer para el control del TimeOut.
   TimeOut.Enabled = False
   ' Envio la siguiente parte del mensaje
   Select Case Paso
      Case 5 To InicioBoundaryAnexo - 1
            Paso = Paso + 1
            Progreso.Value = Progreso.Value + 10
            EnviarDatos (Cabecera(Paso) & vbCrLf)
      Case InicioBoundaryAnexo To InicioAnexo - 1
         If FicheroAnexo <> "" Then
            Paso = Paso + 1
            Progreso.Value = Progreso.Value + 10
            EnviarDatos (Cabecera(Paso) & vbCrLf)
         Else
            ' Envio el mensaje de "cierre"
            Paso = 998
            Progreso.Value = Progreso.Value + 10
            EnviarDatos ("." & vbCrLf)
         End If
      Case InicioAnexo
         If FicheroAnexo <> "" Then
            Open Trim(LblRuta.Caption) For Binary As #3
            ContTotal = 0
            Paso = Paso + 1
            Progreso.Value = Progreso.Value + 10
            EnviarDatos (Cabecera(Paso) & vbCrLf)
         Else
            ' Envio el mensaje de "cierre"
            Paso = 998
            Progreso.Value = Progreso.Value + 10
            EnviarDatos ("." & vbCrLf)
         End If
      Case InicioAnexo + 1
         Salir = False
         Cont = 0
         ContLinea = 0
         Cadena = ""
         While ContTotal <> LOF(3) And Not Salir
            Caracter = Input(1, 3)
            ContTotal = ContTotal + 1
            Cont = Cont + 1
            Trio(Cont) = Asc(Caracter)
            If Cont = 3 Then
               Cuatro(1) = Int(Trio(1) / 4)
               Cuatro(2) = (Trio(1) - Int(Trio(1) / 4) * 4) * 16 + Int(Trio(2) / 16)
               Cuatro(3) = (Trio(2) - (Int(Trio(2) / 16) * 16)) * 4 + Int(Trio(3) / 64)
               Cuatro(4) = Trio(3) - Int(Trio(3) / 64) * 64
               Cont = 0
               ContLinea = ContLinea + 4
               Cadena = Cadena & Mid(Base64, Cuatro(1) + 1, 1) & Mid(Base64, Cuatro(2) + 1, 1) & Mid(Base64, Cuatro(3) + 1, 1) & Mid(Base64, Cuatro(4) + 1, 1)
               If ContLinea = 76 Then
                  Salir = True
               End If
            End If
         Wend
         If ContTotal = LOF(3) Then
            Close #3
            Paso = 900
            Select Case Cont
               Case 1
                  Cuatro(1) = Int(Trio(1) / 4)
                  Cuatro(2) = (Trio(1) - Int(Trio(1) / 4) * 4) * 16
                  Cadena = Cadena & Mid(Base64, Cuatro(1) + 1, 1) & Mid(Base64, Cuatro(2) + 1, 1) & "=="
               Case 2
                  Cuatro(1) = Int(Trio(1) / 4)
                  Cuatro(2) = (Trio(1) - Int(Trio(1) / 4) * 4) * 16 + Int(Trio(2) / 16)
                  Cuatro(3) = (Trio(2) - (Int(Trio(2) / 16) * 16)) * 4
                  Cadena = Cadena & Mid(Base64, Cuatro(1) + 1, 1) & Mid(Base64, Cuatro(2) + 1, 1) & Mid(Base64, Cuatro(3) + 1, 1) & "="
            End Select
         End If
        ' Progreso.Value = Progreso.Value + 76
         EnviarDatos (Cadena & vbCrLf)
      Case 900
         Paso = 901
         ' Envio el mensaje de "cierre"
         Progreso.Value = Progreso.Value + 10
         EnviarDatos (vbCrLf)
      Case 901
         Paso = 902
         ' Envio el mensaje de "cierre"
         Progreso.Value = Progreso.Value + 10
         EnviarDatos ("--" & Boundary & "--" & vbCrLf)
      Case 902
         Paso = 997
         ' Envio el mensaje de "cierre"
         Progreso.Value = Progreso.Value + 10
         EnviarDatos (vbCrLf)
      Case 997
         Paso = 998
         ' Envio el mensaje de "cierre"
         Progreso.Value = Progreso.Value + 10
         EnviarDatos ("." & vbCrLf)
   End Select
End Sub

Private Sub Retardo_Timer()
   ' Despues de enviar el mensaje espero X segundos antes
   ' dar por terminado el envio del mensaje
   Enviar.Enabled = True
   Retardo.Enabled = False
   Progreso.Value = 0
   'Print #1, "------------------------------------"
End Sub

Private Sub TimeOut_Timer()
   Enviar.Enabled = True
   MsgBox "Se agotó el tiempo de espera" & vbCrLf & "Vuelve a intentarlo"
End Sub

Function EnviarDatos(Cadena As String)
   ' actualizo el fichero de log
   ''Print #1, "S: " & Cadena;
   ' Cambio el color del LED de Efectos Especiales.
   Sck.SendData (Cadena)
   ' Este temporizador sirve de "TimeOut"
   ' Si pasan X segundos y aun no hay respuesta se genera un mensaje de error
   TimeOut.Enabled = True
   DoEvents
End Function

Private Sub TxtPara_Change()

   Static YaEstoy As Boolean
    On Local Error Resume Next
    If Not YaEstoy Then
        YaEstoy = True
        unCombo_Change TxtPara.Text, TxtPara, True
        YaEstoy = False
    End If
    Err = 0
 

End Sub

Private Sub TxtPara_GotFocus()
Resp = SendMessageLong(TxtPara.hWnd, &H14F, True, 0)
End Sub

Private Sub TxtPara_KeyDown(KeyCode As Integer, Shift As Integer)
 unCombo_KeyDown KeyCode

End Sub

Private Sub TxtPara_KeyPress(KeyAscii As Integer)
  unCombo_KeyPress KeyAscii
End Sub

Private Sub TxtPara_LostFocus()
'  unCombo_Change TxtPara.Text, TxtPara, True
End Sub
Private Sub PLlenaRegistro()
 sSql = "SELECT codigo AS codigo, correo AS correo FROM Correo WHERE idpersona = '?'" & _
 "ORDER BY correo "
  
 PConsulta 0, SQLParams(sSql, Glo.IDUSUARIO)
 TxtPara.Clear
 If RsC.RecordCount > 0 Then RsC.MoveFirst
 For I = 0 To RsC.RecordCount - 1
     TxtPara.AddItem "" & RsC!CORREO
     TxtPara.ItemData(TxtPara.NewIndex) = "" & RsC!CODIGO
     RsC.MoveNext
 Next I
 RsC.Close
TxtPara.Text = ""
End Sub
