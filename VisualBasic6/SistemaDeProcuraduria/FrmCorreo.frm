VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form FrmCorreo 
   BackColor       =   &H00000000&
   ClientHeight    =   540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   1590
   LinkTopic       =   "Form1"
   ScaleHeight     =   540
   ScaleWidth      =   1590
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer TimeOut 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   150
      Top             =   75
   End
   Begin VB.Timer Retardo 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   1050
      Top             =   75
   End
   Begin MSWinsockLib.Winsock Sck 
      Left            =   600
      Top             =   75
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
      RemotePort      =   25
   End
End
Attribute VB_Name = "FrmCorreo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Ruta As String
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





Public Sub PCorreo(IPServidor As String, _
NombreManda As String, _
CorreoLlega As String, _
Titulo As String, _
Contenido As String)

  Espera (2)

   SMTP = IPServidor
   De = NombreManda
   Para = CorreoLlega
    FicheroAnexo = "" 'sies que tiene archivo adjunto
   Asunto = Titulo
   MensajeSaliente = Contenido

      ' Inicializo el mensaje
      Cabecera(1) = "HELO Atawalabachala"
      Cabecera(2) = "MAIL FROM: <" & De & ">"
      Cabecera(3) = "RCPT TO: <" & Para & ">"
      Cabecera(4) = "DATA"
      Cabecera(5) = "From: " & De
      Cabecera(6) = "To: " & Para
      Cabecera(7) = "Subject: " & Asunto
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
      Cabecera(23) = MensajeSaliente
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

      ' Inicializo la barra de progreso
      
      ' Inicializo el asunto y el mensaje saliente
      If MensajeSaliente = "" Then MensajeSaliente = "Sin Mensaje"
      If Asunto = "" Then Asunto = "Sin asunto"
      ' Anulo el boton de enviar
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
      End If
  
End Sub




Private Sub Form_Unload(Cancel As Integer)

         Sck.Close

End Sub




Private Sub Sck_Connect()
   ConexionEstablecida = True
   Paso = 0
End Sub

Private Sub Sck_DataArrival(ByVal bytesTotal As Long)
   Dim S As String
   Dim C As String * 1
      ' leo los mensajes que me llegan desde el servidor SMTP.
      Sck.GetData S
      'MensajeEntrante.Text = MensajeEntrante.Text & S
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
               EnviarDatos (Cabecera(Paso) & vbCrLf)
            Case 998, 999
               ' Esta es la respuesta al comando "."
               ' Espero un poco antes de desconectar
               Retardo.Enabled = True
               TimeOut.Enabled = False
         End Select
      Else
         Paso = 999
         'Progreso.Value = Progreso.Value + 10
         EnviarDatos ("RSET" & vbCrLf)
      End If
   
End Sub

Private Sub Sck_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
   TimeOut.Enabled = False
   EnviarDatos ("RSET" & vbCrLf)
   MsgBox "(" & Number & ") " & Description
   'Sck.Close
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
            EnviarDatos (Cabecera(Paso) & vbCrLf)
      Case InicioBoundaryAnexo To InicioAnexo - 1
         If FicheroAnexo <> "" Then
            Paso = Paso + 1
            EnviarDatos (Cabecera(Paso) & vbCrLf)
         Else
            ' Envio el mensaje de "cierre"
            Paso = 998
            EnviarDatos ("." & vbCrLf)
         End If
      Case InicioAnexo
         If FicheroAnexo <> "" Then
            Open Ruta For Binary As #3 ' Ruta del archivo a mandar
            ContTotal = 0
            Paso = Paso + 1
            EnviarDatos (Cabecera(Paso) & vbCrLf)
         Else
            ' Envio el mensaje de "cierre"
            Paso = 998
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
         EnviarDatos (Cadena & vbCrLf)
      Case 900
         Paso = 901
         ' Envio el mensaje de "cierre"
         EnviarDatos (vbCrLf)
      Case 901
         Paso = 902
         ' Envio el mensaje de "cierre"
         EnviarDatos ("--" & Boundary & "--" & vbCrLf)
      Case 902
         Paso = 997
         ' Envio el mensaje de "cierre"
         EnviarDatos (vbCrLf)
      Case 997
         Paso = 998
         ' Envio el mensaje de "cierre"
         EnviarDatos ("." & vbCrLf)
   End Select
End Sub

Private Sub Retardo_Timer()
   ' Despues de enviar el mensaje espero X segundos antes
   ' dar por terminado el envio del mensaje
   Retardo.Enabled = False
   'Print #1, "------------------------------------"
End Sub

Private Sub TimeOut_Timer()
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
