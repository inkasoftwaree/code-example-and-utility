VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmMensaje 
   Appearance      =   0  'Flat
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mensaje"
   ClientHeight    =   7965
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11355
   Icon            =   "FrmMensajes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   11355
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   10620
      Top             =   7440
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   170
      ImageHeight     =   30
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMensajes.frx":1CCA
            Key             =   "entrante"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMensajes.frx":5BF4
            Key             =   "enviar"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMensajes.frx":9B1E
            Key             =   "saliente"
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar BarraSale 
      Height          =   330
      Left            =   9000
      TabIndex        =   1
      Top             =   7125
      Width           =   930
      _ExtentX        =   1640
      _ExtentY        =   582
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   1
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "Salir"
         EndProperty
      EndProperty
      MouseIcon       =   "FrmMensajes.frx":DA48
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Height          =   540
      Left            =   60
      TabIndex        =   13
      Top             =   7380
      Width           =   8730
      _ExtentX        =   15399
      _ExtentY        =   953
      ButtonWidth     =   4683
      ButtonHeight    =   953
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            ImageIndex      =   1
            Style           =   2
            Value           =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            ImageIndex      =   2
            Style           =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            ImageIndex      =   3
            Style           =   2
         EndProperty
      EndProperty
      MouseIcon       =   "FrmMensajes.frx":F722
   End
   Begin VB.Frame FrmOpcion 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7170
      Index           =   0
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   11220
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "FrmMensajes.frx":113FC
         Height          =   6195
         Left            =   0
         TabIndex        =   3
         Top             =   0
         Width           =   11190
         _ExtentX        =   19738
         _ExtentY        =   10927
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   13892606
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   67
         TabAction       =   2
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   4
            Size            =   298
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar BarraMarca 
         Height          =   330
         Left            =   60
         TabIndex        =   14
         Top             =   6225
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "marca"
               Object.ToolTipText     =   "Marcar como leido"
            EndProperty
         EndProperty
         MouseIcon       =   "FrmMensajes.frx":11411
      End
   End
   Begin VB.Frame FrmOpcion 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7155
      Index           =   2
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   11220
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "FrmMensajes.frx":130EB
         Height          =   6240
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Width           =   11190
         _ExtentX        =   19738
         _ExtentY        =   11007
         _Version        =   393216
         AllowUpdate     =   -1  'True
         AllowArrows     =   -1  'True
         BackColor       =   13892606
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   67
         TabAction       =   2
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   4
            Size            =   298
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.Toolbar BarraElimina 
         Height          =   330
         Left            =   60
         TabIndex        =   12
         Top             =   6300
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "elimina"
               Object.ToolTipText     =   "Elimina mensaje saliente"
            EndProperty
         EndProperty
         MouseIcon       =   "FrmMensajes.frx":13100
      End
   End
   Begin VB.Frame FrmOpcion 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   2.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7100
      Index           =   1
      Left            =   60
      TabIndex        =   4
      Top             =   60
      Width           =   11220
      Begin VB.ListBox LstPersonal 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3300
         Left            =   4260
         Style           =   1  'Checkbox
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   180
         Width           =   5655
      End
      Begin VB.TextBox TxtMensaje 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1755
         Left            =   60
         MaxLength       =   300
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Tag             =   "Dato"
         Top             =   180
         Width           =   4095
      End
      Begin MSComctlLib.Toolbar BarraGraba 
         Height          =   330
         Left            =   120
         TabIndex        =   7
         Top             =   2280
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   582
         ButtonWidth     =   609
         ButtonHeight    =   582
         Style           =   1
         _Version        =   393216
         BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
            NumButtons      =   1
            BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
               Key             =   "graba"
               Object.ToolTipText     =   "Enviar mensaje"
            EndProperty
         EndProperty
         MouseIcon       =   "FrmMensajes.frx":14DDA
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Mensaje"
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
         TabIndex        =   9
         Top             =   -60
         Width           =   720
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00808080&
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario a enviar"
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
         Left            =   4260
         TabIndex        =   8
         Top             =   -60
         Width           =   1395
      End
   End
   Begin VB.Label LblIDExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblIDExpediente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   10140
      TabIndex        =   0
      Top             =   7500
      Visible         =   0   'False
      Width           =   1350
   End
End
Attribute VB_Name = "FrmMensaje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
''
'Private Sub BarraElimina_ButtonClick(ByVal Button As MSComctlLib.Button)
'  Select Case Button.Key
'         Case "elimina":
'         If Rs3.State = adStateClosed Then Exit Sub
'         If Rs3.RecordCount = 0 Then Exit Sub
'         If MsgBox("Seguro que desea eliminar el Registro", vbQuestion + 4) = 6 Then
'            PConsulta ConsultaRapida, SQLParams("SELECT codigo FROM Mensaje WHERE codigo = '?' AND leido = 1", Rs3!CODIGO)
'            If RsC.RecordCount <> 0 Then
'               MsgBox ("El registro no se puede eliminar porque ya fue leido")
'             Else
'               PConsulta Accion, SQLParams("DELETE FROM Mensaje WHERE codigo = ?  ", Rs3!CODIGO)
'               Call PActualizaSaliente(Val(Trim(LblIDExpediente.Caption)))
'            End If
'         End If
'  End Select
'End Sub
'
'Private Sub BarraGraba_ButtonClick(ByVal Button As MSComctlLib.Button)
'
'  If Trim(TxtMensaje.Text) = "" Then
'     MsgBox ("por favor ingrese mensaje")
'     Exit Sub
'  End If
'
'  Dim I As Integer, Personal As Boolean
'  Personal = False
'  For I = 0 To LstPersonal.ListCount - 1
'      If LstPersonal.Selected(I) = True Then
'         Dim Act As New ClsAccion
'         Act.Accion("Mensaje", Cn) = 1
'         Act.Variable(Numerico, "idexpediente", True) = LblIDExpediente
'         Act.Variable(Caracter, "mensaje", True) = TxtMensaje
'         Act.Variable(Dato, "idenvio") = Glo.IDUSARIO
'         Act.Variable(Dato, "fechaenvio") = "GETDATE()"
'         Act.Variable(Dato, "idrecepcion") = LstPersonal.ItemData(I)
'         Act.Variable(Dato, "leido") = "0"
'         If Act.Ejecuta = True Then
'            MsgBox ("El mensaje fue enviado con exito")
'            Set Act = Nothing
'         End If
'         Personal = True
'      End If
'  Next I
'
'  If Personal = False Then MsgBox ("Por favor seleccione destino")
'
'  Call PActualizaSaliente(Val(Trim(LblIDExpediente.Caption)))
'  DataGrid1.Enabled = True
'  Call PObj(Me, True, True)
'  For I = 0 To LstPersonal.ListCount - 1
'      LstPersonal.Selected(I) = False
'  Next I
'End Sub
'
'Private Sub BarraMarca_ButtonClick(ByVal Button As MSComctlLib.Button)
'  Select Case Button.Key
'         Case "marca":
'              If Rs2.State = adStateClosed Then Exit Sub
'              If Rs2.RecordCount = 0 Then Exit Sub
'              PConsulta Accion, SQLParams("UPDATE Mensaje SET leido = 1 WHERE codigo = '?'", Rs2!CODIGO)
'              Call PActualizaEntrante(Val(Trim(LblIDExpediente.Caption)))
'  End Select
'End Sub
'
'Private Sub BarraSale_ButtonClick(ByVal Button As MSComctlLib.Button)
'  Select Case Button.Key
'         Case "sale"
'              Unload Me
'              Set FrmMensaje = Nothing
'              If Rs2.State = adStateOpen Then Rs2.Close
'              If Rs3.State = adStateOpen Then Rs3.Close
'  End Select
'End Sub
'
'
'Private Sub Form_Load()
'
'   LblIDExpediente.Caption = TConsulta.ID
'   Me.Caption = TConsulta.NOMBRE
'   Call PActualizaEntrante(TConsulta.ID)
'   Call PActualizaSaliente(TConsulta.ID)
'   Call PLlenaRegistro
'
'   BarraGraba.ImageList = FrmExpediente.Image48
'   BarraGraba.Buttons("graba").Image = "mensaje"
'
'   BarraSale.ImageList = FrmExpediente.Image48
'   BarraSale.Buttons("sale").Image = "sale"
'
'   BarraMarca.ImageList = FrmExpediente.Image48
'   BarraMarca.Buttons("marca").Image = "acepto"
'
'   BarraElimina.ImageList = FrmExpediente.Image48
'   BarraElimina.Buttons("elimina").Image = "elimina"
'
'   RemoveMenu GetSystemMenu(Me.hWnd, 0), 6, &H400
'
'End Sub
'
'Private Sub PActualizaEntrante(sCodigo As Double)
'
'    Dim sCondicion As String
'    sCondicion = ""
'
'    If sCodigo <> 0 Then
'       sCondicion = SQLParams(" AND Mensaje.idexpediente = '?' ", sCodigo)
'    End If
'
'
'    sSql = "SELECT Mensaje.codigo , " & _
'    "REPLICATE('0', 4 - LEN(Expediente.legajo)) + CONVERT (nvarchar(4), Expediente.legajo) + '-' + Expediente.año + '-' + Expediente.tipo AS legajo, " & _
'    "Mensaje.fechaenvio, Personal.nombre + ' ' + Personal.apellidop + Personal.apellidom AS personalenvio, " & _
'    "Mensaje.Mensaje, CASE WHEN Mensaje.leido = 1 THEN 'LEIDO' ELSE 'SIN LEER' END " & _
'    "FROM Mensaje " & _
'    "LEFT JOIN Expediente ON Mensaje.idexpediente = Expediente.codigo " & _
'    "LEFT JOIN Personal ON Mensaje.idenvio = Personal.codigo " & _
'    "WHERE Mensaje.idrecepcion = '?' ? " & _
'    "ORDER BY Mensaje.fechaenvio DESC "
'
'    PConsulta Consulta2, SQLParams(sSql, Glo.IDPersonal, sCondicion)
'
'    Set DataGrid1.DataSource = Rs2
'
'    DataGrid1.Columns(0).Width = 0
'
'    DataGrid1.Columns(1).Caption = "Legajo"
'    DataGrid1.Columns(1).Width = 1200
'    DataGrid1.Columns(1).WrapText = True
'
'    DataGrid1.Columns(2).Caption = "Enviado el "
'    DataGrid1.Columns(2).Width = 1200
'    DataGrid1.Columns(2).WrapText = True
'
'    DataGrid1.Columns(3).Caption = "Por"
'    DataGrid1.Columns(3).Width = 2000
'    DataGrid1.Columns(3).WrapText = True
'
'    DataGrid1.Columns(4).Caption = "Mensaje"
'    DataGrid1.Columns(4).Width = 4500
'    DataGrid1.Columns(4).WrapText = True
'
'    DataGrid1.Columns(5).Caption = "Estado"
'    DataGrid1.Columns(5).Width = 1300
'    DataGrid1.Columns(5).WrapText = True
'
'End Sub
'
'Private Sub PActualizaSaliente(sCodigo As Double) 'codigo del expediente
'
'    Dim sCondicion As String
'    sCondicion = ""
'
'    If sCodigo <> 0 Then
'       sCondicion = SQLParams(" AND Mensaje.idexpediente = '?' ", sCodigo)
'    End If
'
'    sSql = "SELECT Mensaje.codigo , " & _
'    "CASE WHEN Mensaje.idexpediente <> 0 THEN  REPLICATE('0', 4 - LEN(Expediente.legajo)) + CONVERT (nvarchar(4), Expediente.legajo) + '-' + Expediente.año + '-' + Expediente.tipo ELSE 'MENSAJE' END AS legajo, " & _
'    "Mensaje.fechaenvio, Personal.nombre + ' ' + Personal.apellidop + Personal.apellidom AS personalenvio, " & _
'    "Mensaje.Mensaje, CASE WHEN Mensaje.leido = 1 THEN 'LEIDO' ELSE 'SIN LEER' END " & _
'    "FROM Mensaje " & _
'    "LEFT JOIN Expediente ON Mensaje.idexpediente = Expediente.codigo " & _
'    "LEFT JOIN Personal ON Mensaje.idrecepcion = Personal.codigo " & _
'    "WHERE Mensaje.idenvio = '?'  ? " & _
'    "ORDER BY Mensaje.leido, Mensaje.fechaenvio DESC "
'
'    PConsulta Consulta3, SQLParams(sSql, Glo.IDUSARIO, sCondicion)
'
'    Set DataGrid2.DataSource = Rs3
'
'    DataGrid2.Columns(0).Width = 0
'
'    DataGrid2.Columns(1).Caption = "Legajo"
'    DataGrid2.Columns(1).Width = 1200
'    DataGrid2.Columns(1).WrapText = True
'
'    DataGrid2.Columns(2).Caption = "Enviado el"
'    DataGrid2.Columns(2).Width = 1200
'    DataGrid2.Columns(2).WrapText = True
'
'    DataGrid2.Columns(3).Caption = "A..."
'    DataGrid2.Columns(3).Width = 2000
'    DataGrid2.Columns(3).WrapText = True
'
'    DataGrid2.Columns(4).Caption = "Mensaje"
'    DataGrid2.Columns(4).Width = 4500
'    DataGrid2.Columns(4).WrapText = True
'
'    DataGrid2.Columns(5).Caption = "Estado"
'    DataGrid2.Columns(5).Width = 1300
'    DataGrid2.Columns(5).WrapText = True
'
'End Sub
'
'Private Sub PLlenaRegistro()
'
'  PConsulta ConsultaRapida, SQLParams("SELECT codigo, nombre + ' ' + apellidop + ' ' + apellidom AS nombre FROM Personal WHERE codigo <> ?  AND pmensaje = 1 ORDER BY orden ", Glo.IDUSARIO)
'  LstPersonal.Clear
'  If RsC.RecordCount > 0 Then RsC.MoveFirst
'  For I = 0 To RsC.RecordCount - 1
'      LstPersonal.AddItem "" & RsC!NOMBRE
'      LstPersonal.ItemData(LstPersonal.NewIndex) = "" & RsC!CODIGO
'      RsC.MoveNext
'  Next I
'  RsC.Close
'
'End Sub
'
'
'Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
'
'  FrmOpcion(0).Visible = False
'  FrmOpcion(1).Visible = False
'  FrmOpcion(2).Visible = False
'  FrmOpcion(Button.Index - 1).Visible = True
'
'End Sub
Private Sub Form_Load()
    
End Sub
