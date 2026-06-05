VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomctl.ocx"
Begin VB.Form FrmBandeja2 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   7665
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   11190
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRecepcion.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7665
   ScaleWidth      =   11190
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtDato 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   800
      Left            =   840
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Tag             =   "Dato"
      Top             =   0
      Width           =   9945
   End
   Begin VB.OptionButton OptEstado 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      Index           =   1
      Left            =   1440
      Picture         =   "FrmRecepcion.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8730
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSComctlLib.Toolbar Barrita 
      Align           =   3  'Align Left
      Height          =   660
      Left            =   0
      Negotiate       =   -1  'True
      TabIndex        =   3
      Top             =   0
      Width           =   360
      _ExtentX        =   635
      _ExtentY        =   1164
      ButtonWidth     =   609
      ButtonHeight    =   582
      Style           =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   10
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sinrecepcion"
            Object.ToolTipText     =   "Documentos que faltan recepcionar"
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "busca"
            Object.ToolTipText     =   "Búsqueda de expedientes y escritos"
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "reporte"
            Object.ToolTipText     =   "Reporte"
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "excel"
            Object.ToolTipText     =   "Exportar a MS Excel"
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "word"
            Object.ToolTipText     =   "Exportar a MSWord"
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "vincula"
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "sale"
            Object.ToolTipText     =   "salir"
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   4305
      Left            =   810
      TabIndex        =   8
      Top             =   1050
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   7594
      _Version        =   393217
      Indentation     =   529
      LineStyle       =   1
      Style           =   7
      FullRowSelect   =   -1  'True
      HotTracking     =   -1  'True
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label lblConsultaExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblConsultaExpediente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3450
      TabIndex        =   7
      Tag             =   "Dato"
      Top             =   6525
      Visible         =   0   'False
      Width           =   1905
   End
   Begin VB.Label lblConsultaEscrito 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "LblConsultaEscrito"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   5925
      TabIndex        =   6
      Tag             =   "Dato"
      Top             =   7125
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.Label lblCriterio 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "lblCriterio"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   5550
      TabIndex        =   5
      Tag             =   "Dato"
      Top             =   0
      Visible         =   0   'False
      Width           =   675
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Expedientes Archivados"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   240
      Left            =   3990
      TabIndex        =   2
      Tag             =   "No"
      Top             =   8730
      Width           =   2340
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Expedientes en Proceso"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   240
      Left            =   2610
      TabIndex        =   1
      Tag             =   "No"
      Top             =   9090
      Width           =   2355
   End
   Begin VB.Menu Mensaje 
      Caption         =   "Mensaje"
      Visible         =   0   'False
      Begin VB.Menu MnuArchivar 
         Caption         =   "Achivar Expediente "
      End
   End
End
Attribute VB_Name = "FrmBandeja2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

'Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd _
As Long, ByVal msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Const TV_FIRST As Long = &H1100
Const TVM_GETNEXTITEM As Long = (TV_FIRST + 10)
Const TVM_DELETEITEM As Long = (TV_FIRST + 1)
Const TVGN_ROOT As Long = &H0
Const WM_SETREDRAW As Long = &HB


Private Const LB_SETTABSTOPS = &H192

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
(ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

Const LVM_FIRST = &H1000&
Const LVM_HITTEST = LVM_FIRST + 18

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type LVHITTESTINFO
    pt As POINTAPI
    Flags As Long
    iItem As Long
    iSubItem As Long
End Type

Dim tt As clsTooltip
Dim m_lCurItemIndex As Long


Dim Obj, Col, I As Integer
Private WithEvents EventsHandler As CEventsHandler 'Manejador de Eventos
Attribute EventsHandler.VB_VarHelpID = -1

Private Sub EventsHandler_RaisedEvent(Sender As Object, EventName As String, EventArgs As Variant)
    Select Case EventName
    Case "Busca"
        If Trim$(EventArgs(0)) <> "" Then
            MuestraExpediente Trim$(EventArgs(0)), Trim$(EventArgs(1))
        End If
    End Select
End Sub

Public Sub Barrita_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Key
    Case "sinrecepcion"
        Unload Me
        Set frmBandeja2 = Nothing
        Dim FrmBandeja1 As FrmBandeja1
        Set FrmBandeja1 = New FrmBandeja1
        FrmBandeja1.Show vbModal
    Case "busca":
        Dim di As CFormsDataAccess
        Set di = New CFormsDataAccess
        Set EventsHandler = New CEventsHandler
        di.Constructor EventsHandler
        di.OpenForm "frmBusca"
        Set di = Nothing
        Set EventsHandler = Nothing
        
    Case "reporte":
        
        If TreeView1.Nodes.Count = 0 Then
            Exit Sub
        End If
        
        If Left(Trim(TreeView1.SelectedItem.Tag), 1) = "1" Then
            
            Dim objRpt1 As clsReporte
            Set objRpt1 = New clsReporte
            Val (Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
            objRpt1.Expediente " And Expediente.codigo = " & (Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))), " And Documento.idexpediente = " & (Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6)))
            Set objRpt1 = Nothing
            
        ElseIf Left(Trim(TreeView1.SelectedItem.Tag), 1) = "2" Then
            
            Dim objRpt2 As clsReporte
            Set objRpt2 = New clsReporte
            objRpt2.Expediente " And Expediente.codigo = " & (Val(Mid(Trim(TreeView1.SelectedItem.Parent.Tag), 3, 6))), " And Documento.codigo = " & (Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6)))
            Set objRpt2 = Nothing
            
        End If
        
    Case "excel":
        If TreeView1.Nodes.Count = 0 Then Exit Sub
        If Left(Trim(TreeView1.SelectedItem.Tag), 1) = "1" Then
            'BasConsulta.PExcelRosa (SQLParams(" Documento.idexpediente = '?'", Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))))
        ElseIf Left(Trim(TreeView1.SelectedItem.Tag), 1) = "2" Then
            'CODIGO = Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
            'Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & CODIGO & "' ")
        End If
        
    Case "word":
        If TreeView1.Nodes.Count = 0 Then Exit Sub
        If Left(Trim(TreeView1.SelectedItem.Tag), 1) = "1" Then
            'BasConsulta.PExcelRosa (SQLParams(" Documento.idexpediente = '?'", Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))))
        ElseIf Left(Trim(TreeView1.SelectedItem.Tag), 1) = "2" Then
            'CODIGO = Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
            'Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & CODIGO & "' ")
        End If
        '        Case "nodo":
        '             TreeView1.Visible = True
        '             Lsv1.Visible = False
        '             Call PMuestraExpedienteNodo(TreeView1, LblConsultaExpediente.Caption, LblConsultaEscrito.Caption)
        '             PEjecuta SQLParams("UPDATE Personal SET vista = '1' WHERE codigo = '?'", Glo.IDUSUARIO)
        '             Glo.Vista = 1
        '        Case "lista":
        '             TreeView1.Visible = False
        '             Lsv1.Visible = True
        '             Call PMuestraExpedienteLista(LblConsultaExpediente.Caption, LblConsultaEscrito.Caption)
        '             PEjecuta SQLParams("UPDATE Personal SET vista = '2' WHERE codigo = '?'", Glo.IDUSUARIO)
        '             Glo.Vista = 2
    Case "vincula"
        
        If TreeView1.Nodes.Count = 0 Then
            Exit Sub
        End If
        
        If Left(Trim(TreeView1.SelectedItem.Tag), 1) = "2" Then
            
            Dim frmVinculo As frmVinculo
            Set frmVinculo = New frmVinculo
            frmVinculo.MoverCursor Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
            frmVinculo.Show vbModal
        End If
        
    Case "sale":
        Unload Me
        Set frmBandeja2 = Nothing
    End Select
End Sub


Private Sub Form_Load()
    Dim objFunciones As ClsFunciones
    Set objFunciones = New ClsFunciones
    objFunciones.QuitarMenuFormulario Me.hwnd
    Set objFunciones = Nothing
    
    Me.Caption = "" & "DOCUMENTOS RECEPCIONADOS DE " & TUsuario.NombreCompleto
    
    
    MuestraExpediente "", " AND Documento.idtiene = " & TUsuario.Codigo
    TreeView1.Visible = True
    
    
    Barrita.ImageList = FrmDibujos.Image48
    Barrita.Buttons("sinrecepcion").Image = "enviado"
    Barrita.Buttons("busca").Image = "busca"
    
    Barrita.Buttons("reporte").Image = "reporte"
    Barrita.Buttons("excel").Image = "excel"
    Barrita.Buttons("word").Image = "word"
    Barrita.Buttons("vincula").Image = "vincula"
    
    
    
    Barrita.Buttons("sale").Image = "sale"
    
    Set tt = New clsTooltip
    tt.Style = TTBalloon
    tt.Icon = TTIconInfo
    
End Sub



Private Sub Form_Resize()
    Call PosicionarControles
End Sub



''Private Sub Lsv1_DblClick()
''     TEvento.GRABA = 2
''     Codigo = Val(Mid(Trim(Lsv1.SelectedItem.Tag), 3, 6))
''     Call BasConsulta.PActualizarDocumento(" AND Documento.codigo = '" & Codigo & "' ")
''
''     frmDocumento.FraResponsable.Visible = True
''     frmDocumento.DataGrid1.Visible = True
''     frmDocumento.FraObservacion.Visible = True
''     frmDocumento.CmdNuevo.Visible = False
''
''     Me.Visible = False
''     frmDocumento.Show vbModal
''     FrmBandeja2.Show vbModal
''End Sub

''Private Sub Lsv1_ItemClick(ByVal Item As MSComctlLib.ListItem)
''TxtDato.Text = Mid(Item.Tag, 9)
''End Sub






Private Sub PosicionarControles()
    
    txtDato.Height = 800
    txtDato.Move Barrita.Width, 0, Me.Width - Barrita.Width
    
    TreeView1.Move Barrita.Width, txtDato.Top + txtDato.Height, Me.Width - (Barrita.Width + 60), Me.Height - (txtDato.Height + 350)
    
    'Lsv2B.Move 0, LblTitulo2.Top + LblTitulo2.Height, Me.Width, Me.Height * 0.211956522
    
    'LblTitulo3.Move 0, Lsv2B.Top + Lsv2B.Height, Me.Width
    'Lsv3.Move 0, LblTitulo3.Top + LblTitulo3.Height, Me.Width, Me.Height * 0.204710145
    
    'FraBotones.Move Me.Width - FraBotones.Width - 50, Lsv3.Top + Lsv3.Height + 30
    
    'LblTotal.Move 0, Lsv3.Top + Lsv3.Height + 30
    
    
End Sub

Public Sub MuestraExpediente(Optional strCriterioExpediente As String = "", Optional strCriterioEscrito As String = "")
    'Barrita_ButtonClick ("busca")
    
    Dim Rs As ADODB.Recordset, objMovimiento As clsMovimiento
    Set objMovimiento = New clsMovimiento
    Dim ND As Node, Nd2 As Node
    Dim sCriterio As String, J As Integer 'opcional
    Dim strTexto As String
    
    
    TreeView1.ImageList = FrmDibujos.Image16
    
    If TPrivilegio.VerTodasLasAreas = False Then
        strCriterioEscrito = strCriterioEscrito & " AND Documento.idtiene = " & TUsuario.Codigo & " "
    End If
    lblCriterio.Caption = strCriterioEscrito & " " & strCriterioExpediente
    
    Set Rs = objMovimiento.MuestraBandeja2(strCriterioExpediente, strCriterioEscrito)
    
    TreeView1.Nodes.Clear
    
    SendMessage TreeView1.hwnd, WM_SETREDRAW, False, 0
    Dim sN As Double: sN = 0
    Dim strExpediente As String * 11
    Dim strMateria As String * 20
    Dim strRegion As String * 12
    Dim strProvincia As String * 15
    Dim strDistrito As String * 20
    
    Dim strEscrito As String * 7
    Dim strDocumento  As String * 20
    Dim strRecurrente As String * 50
        
    If Rs.RecordCount <> 0 Then
        
        Rs.MoveFirst
        
        For I = 0 To Rs.RecordCount - 1
            
            strExpediente = Trim$("" & Rs!Expediente)
            strExpediente = strExpediente & String(11 - Len(strExpediente), " ")
            
            strMateria = Trim$("" & Rs!Materia)
            strMateria = strMateria & String(20 - Len(strMateria), " ")
            
            strRegion = Trim$("" & Rs!Region)
            strRegion = strRegion & String(12 - Len(strRegion), " ")
            
            strProvincia = Trim$("" & Rs!Provincia)
            strProvincia = strProvincia & String(15 - Len(strProvincia), " ")
            
            strDistrito = Trim$("" & Rs!Distrito)
            strDistrito = strDistrito & String(20 - Len(strDistrito), " ")
            
            strTexto = strExpediente & "  " & strMateria & "  " & strRegion & "  " & strProvincia & "  " & strDistrito
            
            'If Rs!varios = "1" Then
            
            Set ND = TreeView1.Nodes.Add(, , , strTexto, "expedientevalido")
            strTexto = "1-" & String(6 - Len(Rs!IDEXPEDIENTE), "0") & Rs!IDEXPEDIENTE
            strTexto = strTexto & "EXPEDIENTE    : " & Rs!Expediente & vbCrLf
            strTexto = strTexto & "FECHA INGRESO : " & Rs!FECHAINGRESOexpediente & vbCrLf
            strTexto = strTexto & "MÁTERIA       : " & Rs!Materia & vbCrLf
            strTexto = strTexto & "UBICACIÓN     : REGIÓN " & Rs!Region & " PROVINCIA " & Rs!Provincia & " DISTRITO " & Rs!Distrito & vbCrLf & vbCrLf
            
            ND.Tag = strTexto
            
            sN = Rs!IDEXPEDIENTE
            
            If Rs.RecordCount <> 0 Then
                For J = 0 To 300
                    If (Rs.EOF = True) Then
                        Exit Sub
                    End If
                    If sN <> Rs!IDEXPEDIENTE Then
                        Exit For
                    End If
                    
                    strEscrito = Trim$("" & Rs!Escrito)
                    strEscrito = strEscrito & String(7 - Len(strEscrito), " ")
                    
                    strDocumento = Trim$("" & Rs!Documento)
                    strDocumento = strDocumento & String(20 - Len(strDocumento), " ")
                    
                    strRecurrente = Trim$("" & Rs!Recurrente & " - " & Rs!Cargo)
                    strRecurrente = strRecurrente & String(50 - Len(strRecurrente), " ")
                    
                    
                    strTexto = strEscrito & " | " & strDocumento & " | " & strRecurrente
                    
                    
                    strTexto = strEscrito & " [" & Rs!Documento & "] [" & Rs!Recurrente & " " & Rs!LE & " " & Rs!Cargo & "]"
                    
                    If Rs!IDTiene = TUsuario.Codigo Then
                        If IsNull(Rs!fechaenvioescrito) Then
                            Set Nd2 = TreeView1.Nodes.Add(ND.Index, tvwChild, , strTexto, "escritovalido")
                        ElseIf Not IsNull(Rs!fechaenvioescrito) Then
                            Set Nd2 = TreeView1.Nodes.Add(ND.Index, tvwChild, , strTexto, "escritoenviado")
                        End If
                    ElseIf Rs!IDTiene <> TUsuario.Codigo Then
                        Set Nd2 = TreeView1.Nodes.Add(ND.Index, tvwChild, , strTexto, "escritoinvalido")
                    End If
                    
                    strTexto = "2-" & String(6 - Len(Rs!idescrito), "0") & Rs!idescrito
                    strTexto = strTexto & "ESCRITO        : " & Rs!Escrito & vbCrLf
                    strTexto = strTexto & "DEL EXPEDIENTE : " & Rs!Expediente & vbCrLf
                    strTexto = strTexto & "FECHA INGRESO  : " & Rs!fechaingresoescrito & vbCrLf
                    strTexto = strTexto & "DOCUMENTO      : " & Rs!Documento & vbCrLf
                    strTexto = strTexto & "RECURRENTE     : " & Rs!Recurrente & " " & Rs!LE & " " & Rs!Cargo & vbCrLf & vbCrLf
                    
                    Nd2.Tag = strTexto
                    Rs.MoveNext
                Next J
            End If
            
        Next I
    End If
    SendMessage TreeView1.hwnd, WM_SETREDRAW, True, 0
    
    Set objMovimiento = Nothing
End Sub



Private Sub TreeView1_Click()
    '         TT.Destroy
    '      'Else
    '         TT.Title = "Multiline tooltip"
    '         TT.TipText = TreeView1.SelectedItem.Tag
    '         TT.Create TreeView1.hwnd
    
    '    Dim ss As Node, s As String, d As Node
    '
    '    Set ss = TreeView1.SelectedItem
    '
    '    s = ss.Key
    '
    '    Set d = TreeView1.Nodes.Add(ss, tvwChild, s, "Hola1!", "escritoenviado")
    '    Set d = TreeView1.Nodes.Add(ss, tvwChild, s, "Hola2!", "escritoenviado")
    
End Sub

Private Sub TreeView1_DblClick()
    
    If TreeView1.Nodes.Count = 0 Then Exit Sub
    
    If Left(Trim(TreeView1.SelectedItem.Tag), 1) = "1" Then
        
        FrmExpediente.MoverCursor Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
        FrmExpediente.Show vbModal
    ElseIf Left(Trim(TreeView1.SelectedItem.Tag), 1) = "2" Then
        FrmDocumento.Accion = VerEscrito
        FrmDocumento.Refresh
        FrmDocumento.MoverCursor 0 & Val(Mid(Trim(TreeView1.SelectedItem.Tag), 3, 6))
        FrmDocumento.Show vbModal
    End If
    
End Sub

Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    '   Dim lvhti As LVHITTESTINFO
    '   Dim lItemIndex As Long
    '
    '   lvhti.pt.x = x / Screen.TwipsPerPixelX
    '   lvhti.pt.y = y / Screen.TwipsPerPixelY
    '   'lItemIndex = SendMessage(TreeView1.hwnd, LVM_HITTEST, 0, lvhti) + 1
    '
    '  ' If m_lCurItemIndex <> lItemIndex Then
    '     ' m_lCurItemIndex = lItemIndex
    '     ' If m_lCurItemIndex = 0 Then   ' no item under the mouse pointer
    '         TT.Destroy
    '      'Else
    '         TT.Title = "Multiline tooltip"
    '         TT.TipText = TreeView1.SelectedItem.Tag
    '         TT.Create TreeView1.hwnd
    '     ' End If
    '   'End If
    
    
End Sub

Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)
    
    '    TT.Destroy
    '     TT.Title = "Multiline tooltip"
    '    TT.TipText = TreeView1.SelectedItem.Tag
    '         TT.Create TreeView1.hwnd
    'TT.Destroy
    
    txtDato.Text = Mid(Node.Tag, 9)
    
    
    
End Sub


Private Sub TxtDato_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If txtDato.Height = 800 Then
        txtDato.Height = 7000
        txtDato.Font.Size = 10
    ElseIf txtDato.Height = 7000 Then
        txtDato.Height = 800
        txtDato.Font.Size = 8
    End If
End Sub

