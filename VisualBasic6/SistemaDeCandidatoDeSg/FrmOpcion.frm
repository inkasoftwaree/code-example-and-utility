VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmFoto 
   BackColor       =   &H80000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lista de Candiadtos"
   ClientHeight    =   8160
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11175
   Icon            =   "FrmOpcion.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8160
   ScaleWidth      =   11175
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox LstTemporal 
      Height          =   255
      Left            =   0
      TabIndex        =   8
      Top             =   8100
      Visible         =   0   'False
      Width           =   2445
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   3705
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   6535
      _Version        =   393217
      Style           =   7
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.ComboBox CboZoom 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmOpcion.frx":038A
      Left            =   4575
      List            =   "FrmOpcion.frx":039D
      TabIndex        =   0
      Text            =   "23"
      Top             =   7170
      Width           =   735
   End
   Begin MSComctlLib.Toolbar Barra 
      Height          =   330
      Left            =   60
      TabIndex        =   6
      Top             =   7200
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "imprime"
            Object.ToolTipText     =   "Imprimir imagenes seleccionadas"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   3345
      Left            =   0
      TabIndex        =   5
      Top             =   3780
      Width           =   5325
      _ExtentX        =   9393
      _ExtentY        =   5900
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      Checkboxes      =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.PictureBox PicContenedor 
      BackColor       =   &H00000000&
      Height          =   7905
      Left            =   5400
      ScaleHeight     =   7845
      ScaleWidth      =   5445
      TabIndex        =   3
      Top             =   0
      Width           =   5505
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   7230
         Left            =   0
         ScaleHeight     =   7200
         ScaleWidth      =   7140
         TabIndex        =   4
         Top             =   0
         Width           =   7170
      End
   End
   Begin VB.VScrollBar VScroll1 
      Height          =   7905
      LargeChange     =   5
      Left            =   10875
      Max             =   100
      TabIndex        =   2
      Top             =   0
      Width           =   255
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      LargeChange     =   5
      Left            =   5400
      Max             =   100
      TabIndex        =   1
      Top             =   7875
      Width           =   5505
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Zoom"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4050
      TabIndex        =   9
      Top             =   7170
      Width           =   465
   End
   Begin VB.Image Image1 
      Height          =   555
      Left            =   2520
      Top             =   8010
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "FrmfOTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Obj
Private Sub Barra_ButtonClick(ByVal Button As MSComctlLib.Button)
   Select Case Button.Key
        Case "imprime"
             For i = 1 To ListView1.ListItems.Count
                 If ListView1.ListItems(i).Checked = True Then
                    Image1.Picture = LoadPicture(Trim(ListView1.ListItems(i).ListSubItems(1)) & Trim(ListView1.ListItems(i).Text))
                    PrintPictureToFitPage Printer, Image1.Picture
                    Printer.EndDoc
                 End If
             Next i
        Case "sale":
             Unload Me
             Set FrmfOTO = Nothing
    End Select
End Sub

Private Sub CboZoom_Click()

  Call PCargaImagen

End Sub

Private Sub CboZoom_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Call PCargaImagen
     Else
      KeyAscii = FNum(KeyAscii)
    End If
End Sub


Private Sub Form_Load()
  Barra.ImageList = FrmPrincipal.Imagen48
  Barra.Buttons("imprime").Image = "imprimir"
  Barra.Buttons("sale").Image = "sale"
  TreeView1.ImageList = FrmPrincipal.Image16
  ListView1.SmallIcons = FrmPrincipal.Image16
  ListView1.Icons = FrmPrincipal.Image16
  ListView1.View = lvwReport
  ListView1.Gridlines = True
  Set Obj = ListView1.ColumnHeaders.Add(, , "Archivo", 4000, lvwColumnLeft) '2
  Set Obj = ListView1.ColumnHeaders.Add(, , "Ubicación", 5000, lvwColumnLeft) '2
 
  PDirectorio TreeView1, TConsulta.Criterio
  
End Sub

Private Sub HScroll1_Change()
Static LastPos As Integer
If HScroll1.Value < LastPos Then
    Picture1.Left = Picture1.Left - (((PicContenedor.Width - (VScroll1.Width + 100)) - Picture1.Width) / 100) * (LastPos - HScroll1.Value)
Else
    Picture1.Left = Picture1.Left + (((PicContenedor.Width - (VScroll1.Width + 100)) - Picture1.Width) / 100) * (HScroll1.Value - LastPos)
End If
LastPos = HScroll1.Value
End Sub


Private Sub PCargaImagen()

 If ListView1.ListItems.Count = 0 Then Exit Sub
 On Local Error GoTo HayError
 
    Image1.Picture = LoadPicture(Trim(ListView1.SelectedItem.SubItems(1)) & Trim(ListView1.SelectedItem.Text))
    Set Picture1 = Nothing

    Dim sX As Double, sY As Double
    sX = Image1.Width * (Val(CboZoom.Text) / 100)
    sY = Image1.Height * (Val(CboZoom.Text) / 100)
 
 Picture1.Move 0, 0, sX, sY

 Picture1.PaintPicture Image1.Picture, 0, 0, sX, sY
 
 Exit Sub
HayError:
 MsgBox (Err.Description)
 Resume Next
 
End Sub



Private Sub ListView1_ItemClick(ByVal Item As MSComctlLib.ListItem)
   Call PCargaImagen
End Sub


Private Sub TreeView1_Click()
'If TreeView1.SelectedItem.Selected = False Then Exit Sub
    
    ListView1.ListItems.Clear
    LstTemporal.AddItem Trim(TreeView1.SelectedItem.Tag)
    
    Do
      PbuscaArchivo LstTemporal.List(0), "*.*"
      LstTemporal.RemoveItem 0
   Loop Until LstTemporal.ListCount = 0

End Sub

Private Sub VScroll1_Change()
Static LastPos As Integer
If VScroll1.Value < LastPos Then
    Picture1.Top = Picture1.Top - (((PicContenedor.Height - (HScroll1.Height + 100)) - Picture1.Height) / 100) * (LastPos - VScroll1.Value)
Else
    Picture1.Top = Picture1.Top + (((PicContenedor.Height - (HScroll1.Height + 100)) - Picture1.Height) / 100) * (VScroll1.Value - LastPos)
End If
LastPos = VScroll1.Value

End Sub


Private Sub PrintPictureToFitPage(Prn As Printer, Pic As Picture)
Const vbHiMetric As Integer = 8
Dim PicRatio As Double
Dim PrnWidth As Double
Dim PrnHeight As Double
Dim PrnRatio As Double
Dim PrnPicWidth As Double
Dim PrnPicHeight As Double
' Determine if picture should be printed in landscape or portrait
' and set the orientation
If Pic.Height >= Pic.Width Then
    Prn.Orientation = vbPRORPortrait ' Taller than wide
Else
    Prn.Orientation = vbPRORLandscape         ' Wider than tall
End If
' Calculate device independent Width to Height ratio for picture
PicRatio = Pic.Width / Pic.Height
' Calculate the dimentions of the printable area in HiMetric
PrnWidth = Prn.ScaleX(Prn.ScaleWidth, Prn.ScaleMode, vbHiMetric)
PrnHeight = Prn.ScaleY(Prn.ScaleHeight, Prn.ScaleMode, vbHiMetric)
' Calculate device independent Width to Height ratio for printer
PrnRatio = PrnWidth / PrnHeight
' Scale the output to the printable area
If PicRatio >= PrnRatio Then
    ' Scale picture to fit full width of printable area
    PrnPicWidth = Prn.ScaleX(PrnWidth, vbHiMetric, Prn.ScaleMode)
    PrnPicHeight = Prn.ScaleY(PrnWidth / PicRatio, vbHiMetric, Prn.ScaleMode)
Else
    ' Scale picture to fit full height of printable area
    PrnPicHeight = Prn.ScaleY(PrnHeight, vbHiMetric, Prn.ScaleMode)
    PrnPicWidth = Prn.ScaleX(PrnHeight * PicRatio, vbHiMetric, Prn.ScaleMode)
End If
' Print the picture using the PaintPicture method
Prn.PaintPicture Pic, 0, 0, PrnPicWidth, PrnPicHeight
End Sub

Private Sub PDirectorio(TV As TreeView, Optional sCriterio As String)

 Dim Nd As Node, Nd2 As Node
 Dim BUSCATODO As String, J As Integer  'opcional
 Dim sTexto As String
 Dim SqlExpediente As String, SqlEscrito As String
 
  
 PConsulta 0, SQLParams("SELECT ruta, vista FROM Ruta WHERE LEFT(ruta,1) <> ':' ?  ", sCriterio)
    

 Dim sN As Double: sN = 0

 If RsC.RecordCount <> 0 Then
    RsC.MoveFirst
    For i = 0 To RsC.RecordCount - 1
         
         
        Set Nd = TV.Nodes.Add(, , , Mid(RsC!Vista, 2), "carpetacerrada", "carpetaabierta")
        Nd.Tag = "" & RsC!Ruta
        RsC.MoveNext
           
    Next i
 End If
  
End Sub



Sub PbuscaArchivo(Ruta As String, sArchivo As String)

Dim FindData As WIN32_FIND_DATA
Dim FindHandle As Long
Dim FindNextHandle As Long
Dim Archivo_ As String

Ruta = Trim$(Ruta)

If Right(Ruta, 1) <> "\" Then
   Ruta = Ruta & "\"
End If

FindHandle = FindFirstFile(Ruta & sArchivo, FindData)
If FindHandle <> 0 Then
  If FindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY Then
    ' It's a directory
    If Left$(FindData.cFileName, 1) <> "." And Left$(FindData.cFileName, 2) <> ".." Then
      Archivo_ = Ruta & Trim$(FindData.cFileName) & "\"
      LstTemporal.AddItem Archivo_
    End If
  Else
   
    Set Obj = ListView1.ListItems.Add(, , FindData.cFileName)
    ListView1.ListItems(ListView1.ListItems.Count).SmallIcon = "archivo"
    ListView1.ListItems(ListView1.ListItems.Count).SubItems(1) = Ruta
   
  End If
End If

' Now loop and find the rest of the files

If FindHandle <> 0 Then
  Do
  
    DoEvents
    
    FindNextHandle = FindNextFile(FindHandle, FindData)
    If FindNextHandle <> 0 Then
      If FindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY Then
        ' It's a directory
        If Left$(FindData.cFileName, 1) <> "." And Left$(FindData.cFileName, 2) <> ".." Then
          Archivo_ = Ruta & Trim$(FindData.cFileName) & "\"
          LstTemporal.AddItem Archivo_
        End If
      Else
       Set Obj = ListView1.ListItems.Add(, , FindData.cFileName)
       ListView1.ListItems(ListView1.ListItems.Count).SmallIcon = "archivo"
       ListView1.ListItems(ListView1.ListItems.Count).SubItems(1) = Ruta
    
      End If
    Else
      Exit Do
    End If
  Loop
End If

' It is important that you close the handle for FindFirstFile
Call FindClose(FindHandle)

End Sub
