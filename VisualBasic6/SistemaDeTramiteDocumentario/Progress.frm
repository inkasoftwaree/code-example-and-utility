VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form frmProgress 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   750
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   4350
   ControlBox      =   0   'False
   Icon            =   "Progress.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   750
   ScaleWidth      =   4350
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin MSComctlLib.ProgressBar prg 
      Height          =   330
      Left            =   75
      TabIndex        =   0
      Top             =   375
      Width           =   4170
      _ExtentX        =   7355
      _ExtentY        =   582
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   0
      Max             =   1.00000e5
   End
   Begin VB.Label lblSubProcess 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   255
      Left            =   2325
      TabIndex        =   2
      Top             =   45
      Width           =   1935
   End
   Begin VB.Label lblProcess 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   255
      Left            =   75
      TabIndex        =   1
      Top             =   45
      Width           =   1935
   End
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents moProgress As Progress
Attribute moProgress.VB_VarHelpID = -1

Private moObject As Object
Private msMethod As String

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Private Function SetProgressColour(ByVal hwnd As Long, ByVal lColor As Long)
    SendMessage hwnd, &H409, 0, ByVal lColor
End Function
Public Sub PassParam(poObject As Object, psMethod As String, poProgress As Progress, pbShowProgress As Boolean, Optional pbSmoothScrolling As Boolean, Optional plProgressColour As Long)
    
    Set moProgress = poProgress
    Set moObject = poObject
    msMethod = psMethod
    
    If (Not pbShowProgress) Then
        prg.Visible = False
        lblProcess.Top = 270
        lblSubProcess.Top = 270
    End If
    
    If (pbSmoothScrolling) Then
        prg.Scrolling = ccScrollingSmooth
    Else
        prg.Scrolling = ccScrollingStandard
    End If
    
    Call SetProgressColour(prg.hwnd, plProgressColour)
    
End Sub

Private Sub Form_Activate()
    
    CallByName moObject, msMethod, VbMethod, moProgress
    Unload Me
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    Set moProgress = Nothing
    Set moObject = Nothing
    
End Sub

Private Sub moProgress_ProcessUpdated(psProcess As String)
    lblProcess = psProcess
    lblProcess.Refresh
End Sub

Private Sub moProgress_ProgressUpdated(pdProgress As Double)
    prg = pdProgress
End Sub

Private Sub moProgress_SubProcessUpdated(psSubProcess As String)
    lblSubProcess = psSubProcess
    lblSubProcess.Refresh
End Sub


