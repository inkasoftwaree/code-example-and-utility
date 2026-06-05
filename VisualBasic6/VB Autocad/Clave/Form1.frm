VERSION 5.00
Begin VB.Form Frm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Clave"
   ClientHeight    =   3000
   ClientLeft      =   4788
   ClientTop       =   3144
   ClientWidth     =   3888
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.4
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   3888
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdEliminar 
      Caption         =   "ELIMINAR"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   1440
      Width           =   1815
   End
   Begin VB.CommandButton CmdModificar 
      Caption         =   "MODIFICAR"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   7
      Top             =   960
      Width           =   1815
   End
   Begin VB.TextBox TxtCantidad 
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      MaxLength       =   6
      TabIndex        =   6
      Top             =   2400
      Width           =   1692
   End
   Begin VB.Frame Frame1 
      Caption         =   "ARCHIVO"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   1575
      Begin VB.OptionButton OptArchivo 
         Caption         =   "sysp.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton OptArchivo 
         Caption         =   "sysd.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton CmdSalir 
      Caption         =   "SALIR"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   1
      Top             =   1920
      Width           =   1815
   End
   Begin VB.CommandButton CmdNuevo 
      Caption         =   "NUEVO"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   0
      Top             =   480
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "CANTIDAD DE EJECUCIONES:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   492
      Left            =   120
      TabIndex        =   8
      Top             =   2280
      Width           =   1572
   End
   Begin VB.Label LblTime 
      AutoSize        =   -1  'True
      Caption         =   "*************"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   216
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   3120
   End
End
Attribute VB_Name = "Frm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim NombreArchivo As String
Dim StringArchivo As String
Dim Res



Private Sub CmdEliminar_Click()
Dim Canal As Integer
Dim Ruta As String
Dim LineaTexto As String
Ruta = "C:\Windows\System\"
If OptArchivo(0).Value = True Then StringArchivo = Trim(OptArchivo(0).Caption)
If OptArchivo(1).Value = True Then StringArchivo = Trim(OptArchivo(1).Caption)
 NombreArchivo = Dir$(Ruta & StringArchivo, vbArchive Or vbHidden Or vbSystem Or vbDirectory)

       If NombreArchivo = StringArchivo Then
            Kill Ruta & StringArchivo
        End If
        If NombreArchivo = "" Then re = MsgBox("El archivo " & StringArchivo & " no existe", vbInformation, "Atencion")
        
End Sub

Private Sub CmdModificar_Click()
Dim Canal As Integer
Dim Ruta As String
Dim LineaTexto As String
Ruta = "C:\Windows\System\"
If OptArchivo(0).Value = True Then StringArchivo = Trim(OptArchivo(0).Caption)
If OptArchivo(1).Value = True Then StringArchivo = Trim(OptArchivo(1).Caption)
 NombreArchivo = Dir$(Ruta & StringArchivo, vbArchive Or vbHidden Or vbSystem Or vbDirectory)

       If NombreArchivo = StringArchivo Then
            Canal = FreeFile
            Open Ruta & StringArchivo For Input As Canal
                Do Until EOF(Canal)
                    Line Input #Canal, LineaTexto
                    TxtCantidad.Text = LineaTexto
                    CmdModificar.Enabled = True
                Loop
            Close
        End If
        If NombreArchivo = "" Then re = MsgBox("El archivo " & StringArchivo & " ,no existe desea crearlo s/n?", vbYesNo, "Atencion")
        If re = vbNo Then
            Exit Sub
        ElseIf re = vbYes Then
            If Trim(TxtCantidad.Text) = "" Then re = MsgBox("Falta poner cantidad de ejecuciones", vbInformation, "Atencion"): Exit Sub
            Canal = FreeFile
            Open Ruta & StringArchivo For Output As Canal
            Print #Canal, (TxtCantidad.Text)
            Close
        End If
        
        
End Sub

Private Sub CmdNuevo_Click()
Dim Canal As Integer
Dim Ruta As String
Dim LineaTexto As String
Ruta = "C:\Windows\System\"
If OptArchivo(0).Value = True Then StringArchivo = Trim(OptArchivo(0).Caption)
If OptArchivo(1).Value = True Then StringArchivo = Trim(OptArchivo(1).Caption)
 NombreArchivo = Dir$(Ruta & StringArchivo, vbArchive Or vbHidden Or vbSystem Or vbDirectory)
       If NombreArchivo = StringArchivo Then
        re = MsgBox("Ya existe el archivo " & StringArchivo & Chr(13) + Chr(10) & " ,desea modificarlo s/n?", vbYesNo, "Atencion")
            If re = vbNo Then Exit Sub
            Canal = FreeFile
            Open Ruta & StringArchivo For Input As Canal
                Do Until EOF(Canal)
                    Line Input #Canal, LineaTexto
                    TxtCantidad.Text = LineaTexto
                    CmdModificar.Enabled = True
                Loop
            Close
        End If
        If NombreArchivo = "" Then
        If Trim(TxtCantidad.Text) = "" Then re = MsgBox("Falta poner cantidad de ejecuciones", vbInformation, "Atencion"): Exit Sub
            Canal = FreeFile
            Open Ruta & StringArchivo For Output As Canal
            Print #Canal, (TxtCantidad.Text)
            Close
        End If
End Sub


Private Sub CmdSalir_Click()
End
End Sub











Public Sub BuscarArchivo(RutaDirectorio As String, Archivo As String)
        
        
        RutaDirectorio = Trim$(RutaDirectorio)
        
        If Right$(RutaDirectorio, 1) <> "\" Then
          RutaDirectorio = RutaDirectorio & "\"
        End If
        
        NombreArchivo = Dir$(RutaDirectorio & Archivo, vbArchive Or vbHidden Or vbSystem Or vbDirectory)
        Do
          DoEvents
          If NombreArchivo = "" Then
          
            Res = MsgBox("Archivo " & StringArchivo & " no encontrado", vbInformation, "Busqueda")
            
            
            Exit Do
          Else
            If (GetAttr(RutaDirectorio & NombreArchivo) And vbDirectory) = vbDirectory Then
              If Left$(NombreArchivo, 1) <> "." And Left$(NombreArchivo, 2) <> ".." Then
                Lista.AddItem RutaDirectorio & NombreArchivo & "\"
              End If
            Else
              Lista.AddItem RutaDirectorio & NombreArchivo
            End If
          End If
          
          NombreArchivo = Dir$
        Loop

End Sub

Private Sub OptArchivo_Click(Index As Integer)
CmdNuevo.Enabled = True
CmdModificar.Enabled = True
CmdEliminar.Enabled = True
End Sub

Private Sub TxtCantidad_Change()
If Not IsNumeric(Trim(TxtCantidad.Text)) Then
       TxtCantidad.Text = ""
    End If
End Sub


