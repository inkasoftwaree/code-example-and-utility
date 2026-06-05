VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmRecepcionSecretariaTmp 
   BackColor       =   &H00000000&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   6960
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11265
   ClipControls    =   0   'False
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
   Icon            =   "FrmArchivo.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6960
   ScaleWidth      =   11265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdBusca 
      Appearance      =   0  'Flat
      Caption         =   "&Busc"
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
      Left            =   8685
      Picture         =   "FrmArchivo.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Enviar al Responsable Asignado"
      Top             =   6000
      Width           =   600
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
      Left            =   10560
      Picture         =   "FrmArchivo.frx":1594
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir"
      Top             =   6000
      Width           =   600
   End
   Begin VB.CommandButton CmdActualizar 
      Appearance      =   0  'Flat
      Caption         =   "&Actualizar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   9435
      Picture         =   "FrmArchivo.frx":1E5E
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Actualizar"
      Top             =   6000
      Width           =   1000
   End
   Begin MSComctlLib.ListView Lsv2 
      Height          =   5595
      Left            =   0
      TabIndex        =   3
      Top             =   300
      Width           =   11205
      _ExtentX        =   19764
      _ExtentY        =   9869
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      HoverSelection  =   -1  'True
      TextBackground  =   -1  'True
      _Version        =   393217
      ForeColor       =   0
      BackColor       =   8438015
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   -60
      X2              =   11940
      Y1              =   240
      Y2              =   240
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      Caption         =   "ASIGNACIÓN DE DOCUMENTOS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   -60
      TabIndex        =   4
      Top             =   0
      Width           =   11595
   End
End
Attribute VB_Name = "FrmRecepcionSecretariaTmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Obj
Dim Codigo As Double, IDEXPEDIENTE As Double
Dim CRITERIOBUSCA As String

Public Sub PEnviaSecretario(Optional sCriterio As String = "")
 Lsv2.ListItems.Clear

 sSql = "SELECT Documento.codigo AS codigo, Documento.fechaenvio AS fechaenvio, TipoExpediente.detalle AS tipoexpediente," & _
 "REPLICATE('0', 4 - LEN(Expediente.expediente)) + CONVERT (nvarchar(5), Expediente.expediente) AS expediente, " & _
 "Expediente.año AS año, Procedencia.nombre AS procedencia, " & _
 "REPLICATE('0', 3 - LEN(Documento.escritonumero)) + CONVERT (nvarchar(5), Documento.escritonumero) AS escritonumero, " & _
 "Documento.escritoletra AS escritoletra, TipoMateria.nombre AS materia, " & _
 "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS personal, " & _
 "#Personal.nombre + ' ' + #Personal.apellidop + ' ' + #Personal.apellidom AS responsableasignado, " & _
 "Expediente.codigo AS idexpediente, Documento.recepcion AS fecharecepcion " & _
 "FROM Documento " & _
 "LEFT JOIN Expediente ON Documento.idexpediente = Expediente.codigo " & _
 "LEFT JOIN Personal ON Documento.idrecepcion = Personal.codigo " & _
 "LEFT JOIN #Personal ON Expediente.idtiene = #Personal.codigo " & _
 "LEFT JOIN TipoMateria ON Expediente.idmateria = TipoMateria.codigo " & _
 "LEFT JOIN Procedencia ON Expediente.idprocedencia = Procedencia.codigo " & _
 "LEFT JOIN TipoExpediente ON Expediente.idtipo = TipoExpediente.codigo " & _
 "WHERE Documento.idestado = '0' AND Expediente.idarearecepcion = '?' ? " & _
 "ORDER BY Documento.fechaenvio DESC,  Documento.fechaingreso "
 PConsulta 0, SQLParams(sSql, Glo.IDAREA, sCriterio)

 If RsC.RecordCount <> 0 Then
    RsC.MoveFirst
    For i = 1 To RsC.RecordCount
        If 0 & RsC!EXPEDIENTE <> 0 Then
           Set Obj = Lsv2.ListItems.Add(i, , "" & RsC!TIPOEXPEDIENTE & "-" & RsC!EXPEDIENTE & "-" & RsC!AÑO)
           Obj.SubItems(1) = "" & RsC!ESCRITONUMERO & "-" & RsC!ESCRITOLETRA
          Else
           Set Obj = Lsv2.ListItems.Add(i, , "" & RsC!Procedencia)
        End If
        
        If Not IsNull(RsC!Personal) Then
           Lsv2.ListItems(i).ForeColor = vbRed
        End If
        
        Lsv2.ListItems(i).Tag = "" & RsC!Codigo
        Lsv2.ListItems(i).ToolTipText = "Fecha Recepciòn: " & RsC!FechaRecepcion
        Lsv2.ListItems(i).SmallIcon = 2
                      

        Obj.SubItems(2) = "" & RsC!Materia
        Obj.SubItems(3) = "" & RsC!Personal
        Obj.SubItems(4) = "" & RsC!fechaenvio
        Obj.SubItems(5) = "" & RsC!IDEXPEDIENTE
        Obj.SubItems(6) = "" & RsC!responsableasignado
        
        RsC.MoveNext
    Next i
        
 End If
 
End Sub

Private Sub CmdActualizar_Click()
  
  Call PEnviaSecretario

End Sub




Private Sub CmdSalir_Click()
 Unload Me
End Sub

Private Sub Form_Load()
 Dim Col

 Lsv2.ColumnHeaders.Clear
 Lsv2.CheckBoxes = False
 
 Lsv2.ColumnHeaderIcons = FrmPrincipal.ImageList1
  
 Lsv2.SmallIcons = FrmPrincipal.ImageList1
  
 Lsv2.Icons = FrmPrincipal.ImageList1
 
 Set Col = Lsv2.ColumnHeaders.Add(, , "Expediente", 1300, lvwColumnLeft) '2
 Set Col = Lsv2.ColumnHeaders.Add(, , "Escrito", 850, lvwColumnLeft) '3
 Set Col = Lsv2.ColumnHeaders.Add(, , "Materia", 1800, lvwColumnLeft) '4
 Set Col = Lsv2.ColumnHeaders.Add(, , "Enviado a", 2500, lvwColumnLeft) '3
 Set Col = Lsv2.ColumnHeaders.Add(, , "Fecha Envio", 2000, lvwColumnLeft) '3
 Set Col = Lsv2.ColumnHeaders.Add(, , "IDExpediente", 0, lvwColumnLeft)  '3
 Set Col = Lsv2.ColumnHeaders.Add(, , "Responsable Expediente", 2500, lvwColumnLeft)  '3


 Lsv2.View = lvwReport
 Lsv2.Gridlines = True
  Call PEnviaSecretario
End Sub

Private Sub Lsv2_DblClick()
 
 
 If Lsv2.ListItems.Count = 0 Then Exit Sub

  Codigo = 0 & Val(Lsv2.ListItems(Lsv2.SelectedItem.Index).Tag)
  TEvento.GRABA = 2
  Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & Codigo & "' ")
  FrmDocumento.FraResponsable.Visible = True
  FrmDocumento.DataGrid1.Visible = True
  FrmDocumento.FraObservacion.Visible = True
  'anexos
  FrmDocumento.CmdNuevo.Visible = False
 

  Me.Visible = False
  FrmDocumento.Show vbModal
  FrmRecepcionSecretariaTmp.Show vbModal
End Sub

Private Sub Lsv2_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

  If Button = 2 Then
  
     Codigo = 0 & Val(Lsv2.ListItems(Lsv2.SelectedItem.Index).ListSubItems(5))
          
     sSql = "SELECT Personal.nombre + ' ' + Personal.apellidop + ' ' + " & _
     "Personal.apellidom AS responsable, TipoCargo.nombre AS cargo, TipoArea.nombre AS area " & _
     "FROM Expediente LEFT JOIN Personal ON Expediente.idtiene = Personal.codigo " & _
     "LEFT JOIN TipoCargo ON Personal.idcargo = TipoCargo.codigo " & _
     "LEFT JOIN TipoArea ON Personal.idarea = TipoArea.codigo " & _
     "WHERE Expediente.codigo = '?' "
     
     PConsulta 0, SQLParams(sSql, Codigo)
    
     If RsC.RecordCount <> 0 Then
        MsgBox ("El Expediente : " & Lsv2.ListItems(Lsv2.SelectedItem.Index).Text & _
        ", lo tiene en este momento  " & Chr(13) & "Nombre: " & RsC!responsable & Chr(13) & _
        "Cargo: " & RsC!Cargo & Chr(13) & _
        "Area: " & RsC!AREA & Chr(13) & _
        "lo puede enviar al mismo responsable o lo puede enviar a otro Responsable")
     End If
          
          
          
  End If
  
  
  
End Sub




