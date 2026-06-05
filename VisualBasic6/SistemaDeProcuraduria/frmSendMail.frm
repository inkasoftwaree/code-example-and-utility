VERSION 5.00
Begin VB.Form frmSendMail 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Simple Mail Sender"
   ClientHeight    =   7470
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9360
   Icon            =   "frmSendMail.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7470
   ScaleWidth      =   9360
   StartUpPosition =   2  'CenterScreen
   Begin SIPROCURA.Socket Winsock1 
      Left            =   5895
      Top             =   1935
      _extentx        =   741
      _extenty        =   741
   End
   Begin VB.CommandButton CmdSale 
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
      Left            =   8400
      Picture         =   "frmSendMail.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Salir"
      Top             =   2640
      Width           =   800
   End
   Begin VB.CommandButton cmdSend 
      Appearance      =   0  'Flat
      Caption         =   "&Enviar"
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
      Left            =   7500
      Picture         =   "frmSendMail.frx":1FD4
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Buscar"
      Top             =   2640
      Width           =   800
   End
   Begin VB.Frame Frame4 
      Caption         =   "Reply To:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      TabIndex        =   19
      Top             =   2640
      Width           =   5265
      Begin VB.TextBox txtReplyToName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1635
         TabIndex        =   4
         Top             =   180
         Width           =   3555
      End
      Begin VB.TextBox txtReplyTo 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1635
         TabIndex        =   5
         Top             =   555
         Width           =   3555
      End
      Begin VB.Label Label9 
         Caption         =   "Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   285
         Width           =   975
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "E-mail address:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   1365
      End
   End
   Begin VB.TextBox txtHost 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1380
      TabIndex        =   18
      Text            =   "192.168.1.3"
      Top             =   75
      Width           =   3975
   End
   Begin VB.TextBox txtSubject 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   915
      TabIndex        =   6
      Text            =   "Hi"
      Top             =   3735
      Width           =   8295
   End
   Begin VB.Frame Frame3 
      Caption         =   "Recipient:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      TabIndex        =   15
      Top             =   1560
      Width           =   5265
      Begin VB.TextBox txtRecipient 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         TabIndex        =   3
         Text            =   "jabregu@jne.gob.pe"
         Top             =   555
         Width           =   3495
      End
      Begin VB.TextBox txtRecipientName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1680
         TabIndex        =   2
         Text            =   "micor"
         Top             =   195
         Width           =   3495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "E-mail address:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   17
         Top             =   645
         Width           =   1365
      End
      Begin VB.Label Label6 
         Caption         =   "Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   285
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Sender:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   60
      TabIndex        =   12
      Top             =   480
      Width           =   5265
      Begin VB.TextBox txtSenderName 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1635
         TabIndex        =   0
         Text            =   "webmi"
         Top             =   240
         Width           =   3555
      End
      Begin VB.TextBox txtSender 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1635
         TabIndex        =   1
         Text            =   "wmix@mixmail.com"
         Top             =   660
         Width           =   3555
      End
      Begin VB.Label Label5 
         Caption         =   "Name:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   14
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "E-mail address:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   13
         Top             =   660
         Width           =   1365
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Archivos adjuntos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   60
      TabIndex        =   11
      Top             =   5940
      Width           =   9195
      Begin VB.CommandButton cmdRemove 
         Appearance      =   0  'Flat
         Caption         =   "Elimina"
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
         Left            =   8280
         Picture         =   "frmSendMail.frx":3C9E
         Style           =   1  'Graphical
         TabIndex        =   25
         ToolTipText     =   "Salir"
         Top             =   300
         Width           =   800
      End
      Begin VB.CommandButton cmdAddFile 
         Appearance      =   0  'Flat
         Caption         =   "Añade"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   7440
         Picture         =   "frmSendMail.frx":5968
         Style           =   1  'Graphical
         TabIndex        =   24
         ToolTipText     =   "Salir"
         Top             =   300
         Width           =   800
      End
      Begin VB.ListBox lstAttachments 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1020
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   7275
      End
   End
   Begin VB.TextBox txtMessage 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   60
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   7
      Top             =   4200
      Width           =   9135
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Asunto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   10
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "SMTP Host:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   60
      TabIndex        =   9
      Top             =   120
      Width           =   1065
   End
End
Attribute VB_Name = "frmSendMail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Enum SMTP_State
    MAIL_CONNECT
    MAIL_HELO
    MAIL_FROM
    MAIL_RCPTTO
    MAIL_DATA
    MAIL_DOT
    MAIL_QUIT
End Enum

Private m_State As SMTP_State
Private m_strEncodedFiles As String
'

Private Sub cmdAddFile_Click()
    Dim varResultado As String
    varResultado = CajaComun.DialogFile(Me.hwnd, Abrir, "Cargar archivo", "*.*", "", "", "")
    If varResultado <> "" Then
        'Dim varFilePath As Variant
        'Dim strMyDocs As String
        'strMyDocs = GetSpecialFolderLocation(Me.hwnd)
        'varFilePath = CommFileDialog(strMyDocs, , , , , "File to attach", Me.hwnd)
        'If Not IsNull(varFilePath) Then lstAttachments.AddItem CStr(varFilePath)
        If Not IsNull(varResultado) Then lstAttachments.AddItem CStr(varResultado)
    End If
    
    
End Sub




Private Sub cmdRemove_Click()
    
    On Error Resume Next
    
    lstAttachments.RemoveItem lstAttachments.ListIndex
    
End Sub

Private Sub CmdSale_Click()
    Unload Me
    Set frmSendMail = Nothing
End Sub

Private Sub cmdSend_Click()
    
    '    Dim objusuario As ClsUsuario, rs As ADODB.Recordset, I As Integer
    '    Set objusuario = New ClsUsuario
    '    Set rs = objusuario.email
    '    If rs.RecordCount <> 0 Then
    '        rs.MoveFirst
    '        For I = 0 To rs.RecordCount
    '            txtRecipient.Text = LCase("" & rs!email1)
    
    Call Acepto
    '            rs.MoveNext
    '        Next I
    '    End If
    
End Sub

Private Sub Form_Load()
    '
    'clear all textboxes
    '
    For Each ctl In Me.Controls
        If TypeOf ctl Is TextBox Then
            ctl.Text = ""
        End If
    Next
    '
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set m_colAttachments = Nothing
End Sub

Private Sub Winsock1_DataArrival(ByVal bytesTotal As Long)
    
    Dim strServerResponse   As String
    Dim strResponseCode     As String
    Dim strDataToSend       As String
    '
    'Retrive data from winsock buffer
    '
    Winsock1.GetData strServerResponse
    '
    Debug.Print strServerResponse
    '
    'Get server response code (first three symbols)
    '
    strResponseCode = Left(strServerResponse, 3)
    '
    'Only these three codes tell us that previous
    'command accepted successfully and we can go on
    '
    If strResponseCode = "250" Or _
    strResponseCode = "220" Or _
    strResponseCode = "354" Then
    
    Select Case m_State
    Case MAIL_CONNECT
        'Change current state of the session
        m_State = MAIL_HELO
        '
        'Remove blank spaces
        strDataToSend = Trim$(txtSender)
        '
        'Retrieve mailbox name from e-mail address
        strDataToSend = Left$(strDataToSend, _
        InStr(1, strDataToSend, "@") - 1)
        'Send HELO command to the server
        Winsock1.SendData "HELO " & strDataToSend & vbCrLf
        '
        Debug.Print "HELO " & strDataToSend
        '
    Case MAIL_HELO
        '
        'Change current state of the session
        m_State = MAIL_FROM
        '
        'Send MAIL FROM command to the server
        Winsock1.SendData "MAIL FROM:" & Trim$(txtSender) & vbCrLf
        '
        Debug.Print "MAIL FROM:" & Trim$(txtSender)
        '
    Case MAIL_FROM
        '
        'Change current state of the session
        m_State = MAIL_RCPTTO
        '
        'Send RCPT TO command to the server
        Winsock1.SendData "RCPT TO:" & Trim$(txtRecipient) & vbCrLf
        '
        Debug.Print "RCPT TO:" & Trim$(txtRecipient)
        '
    Case MAIL_RCPTTO
        '
        'Change current state of the session
        m_State = MAIL_DATA
        '
        'Send DATA command to the server
        Winsock1.SendData "DATA" & vbCrLf
        '
        Debug.Print "DATA"
        '
    Case MAIL_DATA
        '
        'Change current state of the session
        m_State = MAIL_DOT
        '
        'So now we are sending a message body
        'Each line of text must be completed with
        'linefeed symbol (Chr$(10) or vbLf) not with vbCrLf - This is wrong, it should be vbCrLf
        'see   http://cr.yp.to/docs/smtplf.html       for details
        '
        'Send Subject line
        Winsock1.SendData "From:" & txtSenderName & " <" & txtSender & ">" & vbCrLf
        Winsock1.SendData "To:" & txtRecipientName & " <" & txtRecipient & ">" & vbCrLf
        
        '
        Debug.Print "Subject: " & txtSubject
        '
        If Len(txtReplyTo.Text) > 0 Then
            Winsock1.SendData "Subject:" & txtSubject & vbCrLf
            Winsock1.SendData "Reply-To:" & txtReplyToName & " <" & txtReplyTo & ">" & vbCrLf & vbCrLf
        Else
            Winsock1.SendData "Subject:" & txtSubject & vbCrLf & vbCrLf
        End If
        'Dim varLines() As String
        'Dim varLine As String
        Dim strMessage As String
        'Dim i
        '
        'Add atacchments
        strMessage = txtMessage & vbCrLf & vbCrLf & m_strEncodedFiles
        'clear memory
        m_strEncodedFiles = ""
        'Debug.Print Len(strMessage)
        'These lines aren't needed, see
        '
        'http://cr.yp.to/docs/smtplf.html for details
        '
        '*****************************************
        'Parse message to get lines (for VB6 only)
        'varLines() = Split(strMessage, vbNewLine)
        'Parse message to get lines (for VB5 and lower)
        'SplitMessage strMessage, varLines()
        'clear memory
        'strMessage = ""
        '
        'Send each line of the message
        'For i = LBound(varLines()) To UBound(varLines())
        '    Winsock1.SendData varLines(i) & vbCrLf
        '    '
        '    Debug.Print varLines(i)
        'Next
        '
        '******************************************
        Winsock1.SendData strMessage & vbCrLf
        strMessage = ""
        '
        'Send a dot symbol to inform server
        'that sending of message comleted
        Winsock1.SendData "." & vbCrLf
        '
        Debug.Print "."
        '
    Case MAIL_DOT
        'Change current state of the session
        m_State = MAIL_QUIT
        '
        'Send QUIT command to the server
        Winsock1.SendData "QUIT" & vbCrLf
        '
        Debug.Print "QUIT"
    Case MAIL_QUIT
        '
        'Close connection
        Winsock1.CloseSck
        '
    End Select
    
Else
    '
    'If we are here server replied with
    'unacceptable respose code therefore we need
    'close connection and inform user about problem
    '
    Winsock1.CloseSck
    '
    If Not m_State = MAIL_QUIT Then
        '       Dim obj As ClsConexion
        '       Set obj = New ClsConexion
        '       obj.Actualizacion
        
        MsgBox "SMTP Error: " & strServerResponse, _
        vbInformation, "SMTP Error"
    Else
        'MsgBox "Message sent successfuly.", vbInformation
    End If
    '
End If

End Sub

Private Sub Winsock1_Error(ByVal Number As Integer, Description As String, ByVal sCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
    
    MsgBox "Winsock Error number " & Number & vbCrLf & _
    Description, vbExclamation, "Winsock Error"
    
End Sub


Private Sub SplitMessage(strMessage As String, strlines() As String)
    Dim intAccs As Long
    Dim I
    Dim lngSpacePos As Long, lngStart As Long
    strMessage = Trim$(strMessage)
    lngSpacePos = 1
    lngSpacePos = InStr(lngSpacePos, strMessage, vbNewLine)
    Do While lngSpacePos
        intAccs = intAccs + 1
        lngSpacePos = InStr(lngSpacePos + 1, strMessage, vbNewLine)
    Loop
    ReDim strlines(intAccs)
    lngStart = 1
    For I = 0 To intAccs
        lngSpacePos = InStr(lngStart, strMessage, vbNewLine)
        If lngSpacePos Then
            strlines(I) = Mid(strMessage, lngStart, lngSpacePos - lngStart)
            lngStart = lngSpacePos + Len(vbNewLine)
        Else
            strlines(I) = Right(strMessage, Len(strMessage) - lngStart + 1)
        End If
    Next
End Sub
Public Sub Acepto()
    Dim I As Integer
    Dim strServer As String, ColonPos As Integer, lngPort As Long
    '
    'prepare attachments
    '
    For I = 0 To lstAttachments.ListCount - 1
        'lstAttachments.ListIndex = i
        m_strEncodedFiles = m_strEncodedFiles & _
        UUEncodeFile(lstAttachments.List(I)) & vbCrLf
    Next I
    
    strServer = Trim(txtHost)
    'find out if the sender is using a Proxy server
    ColonPos = InStr(strServer, ":")
    If ColonPos = 0 Then
        'no proxy so use standard SMTP port
        Winsock1.Connect strServer, 25
    Else
        'Proxy, so get proxy port number and parse out the server name or IP address
        lngPort = CLng(Right$(strServer, Len(strServer) - ColonPos))
        strServer = Left$(strServer, ColonPos - 1)
        Winsock1.Connect strServer, lngPort
    End If
    m_State = MAIL_CONNECT
    
End Sub
