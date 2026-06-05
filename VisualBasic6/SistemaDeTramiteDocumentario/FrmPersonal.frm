VERSION 5.00
Begin VB.Form frmEnvio 
   BackColor       =   &H00000000&
   Caption         =   "Enviar"
   ClientHeight    =   1530
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10395
   Icon            =   "FrmPersonal.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1530
   ScaleWidth      =   10395
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSale 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   9525
      Picture         =   "FrmPersonal.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Salir"
      Top             =   600
      Width           =   800
   End
   Begin VB.CommandButton cmdAcepta 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   850
      Left            =   8700
      Picture         =   "FrmPersonal.frx":1CD6
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "Graba"
      ToolTipText     =   "Aceptar"
      Top             =   600
      Width           =   750
   End
   Begin Documento.cCbo cboEstado 
      Height          =   390
      Left            =   1425
      TabIndex        =   1
      Top             =   1050
      Width           =   3015
      _extentx        =   5318
      _extenty        =   688
   End
   Begin Documento.cCbo cboResponsable 
      Height          =   390
      Left            =   1425
      TabIndex        =   0
      Top             =   600
      Width           =   7140
      _extentx        =   12594
      _extenty        =   688
   End
   Begin Documento.cCbo cboSubArea 
      Height          =   390
      Left            =   1425
      TabIndex        =   6
      Top             =   150
      Width           =   8865
      _extentx        =   15637
      _extenty        =   688
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Area "
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   7
      Tag             =   "No"
      Top             =   150
      Width           =   915
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estado"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   5
      Tag             =   "No"
      Top             =   1050
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Responsable"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9
         Charset         =   0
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
      Top             =   600
      Width           =   1215
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuMensaje 
         Caption         =   "MnuMensaje"
      End
   End
End
Attribute VB_Name = "frmEnvio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_EventsHandler As CEventsHandler  'Manejador de eventos
Private bolActivo As Boolean

Public Property Set EventsHandler(v As CEventsHandler) 'Manejador de eventos

    Set m_EventsHandler = v
    
End Property


Private Sub cboSubArea_Click()

    If bolActivo = False Then Exit Sub
    
    cboResponsable.ID1 = Val(cboSubArea.Dato1)
    cboResponsable.ID2 = cboSubArea.Codigo
    cboResponsable.EjecutaConsulta (comboUsuarioPorAreaSubArea)
    
End Sub

Private Sub cmdAcepta_Click()

    Aceptar
    
End Sub

Private Sub CmdSale_Click()

    Unload Me
    Set frmEnvio = Nothing
    
End Sub

Private Sub Form_Activate()

    If cboResponsable.Visible = True Then cboResponsable.SetFocus
    
End Sub

Private Sub Form_Load()

    bolActivo = False
        
    cboSubArea.EjecutaConsulta (comboSubArea)
    cboEstado.EjecutaConsulta (comboEstado)
    
    bolActivo = True
    
    cboEstado.Codigo = TDefecto.CodigoEstado
    
    cboSubArea.Codigo = TDefecto.CodigoSubArea
           
End Sub

Private Sub Aceptar()
    
    If cboSubArea.Codigo = 0 Then
       MsgBox ("Por favor Escoja Area de envio")
       Exit Sub
    End If
    
    If cboEstado.Codigo = 0 Then
       MsgBox ("Por favor Escoja Estado")
       Exit Sub
    End If
    
    Dim arrArgumentos
    arrArgumentos = Array(cboSubArea.Codigo, cboSubArea.Nombre, _
                    cboResponsable.Codigo, cboResponsable.Nombre, _
                    cboEstado.Codigo, cboEstado.Nombre)
    
    m_EventsHandler.Trigger Nothing, "Area", arrArgumentos
    
    Unload Me
    Set frmEnvio = Nothing
    
End Sub


