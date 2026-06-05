VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.UserControl cGenerado 
   ClientHeight    =   4035
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   4035
   ScaleWidth      =   12615
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   25000
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11445
      Begin VB.CommandButton cmdAgrega 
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
         Height          =   750
         Index           =   0
         Left            =   2700
         Picture         =   "cGenerado.ctx":0000
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar registro"
         Top             =   90
         Visible         =   0   'False
         Width           =   750
      End
      Begin VB.TextBox txtDetalle 
         BackColor       =   &H00000040&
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
         Height          =   960
         Index           =   0
         Left            =   4320
         MaxLength       =   550
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   0
         Visible         =   0   'False
         Width           =   7080
      End
      Begin VB.CommandButton cmdElimina 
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
         Height          =   750
         Index           =   0
         Left            =   3510
         Picture         =   "cGenerado.ctx":1CCA
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Tag             =   "Elimina"
         ToolTipText     =   "Eliminar registro"
         Top             =   90
         Visible         =   0   'False
         Width           =   750
      End
      Begin MSComCtl2.DTPicker txtFecha 
         Height          =   360
         Index           =   0
         Left            =   810
         TabIndex        =   6
         Tag             =   "Dato"
         Top             =   540
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   635
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yyyy hh:mm:ss tt"
         Format          =   58851329
         CurrentDate     =   38622
      End
      Begin VB.Label lblModificado 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "0"
         Height          =   285
         Index           =   0
         Left            =   450
         TabIndex        =   11
         Top             =   630
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.Label lblFecha 
         BackColor       =   &H00000000&
         Caption         =   "FECHA"
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   0
         Left            =   90
         TabIndex        =   10
         Top             =   540
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.Label lblTipo 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Numero"
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Index           =   0
         Left            =   90
         TabIndex        =   9
         Top             =   90
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.Label lblCodigo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "0"
         Height          =   195
         Index           =   0
         Left            =   2625
         TabIndex        =   8
         Top             =   750
         Visible         =   0   'False
         Width           =   315
      End
      Begin VB.Label lblIDTipo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFC0FF&
         Caption         =   "0"
         Height          =   195
         Index           =   0
         Left            =   90
         TabIndex        =   7
         Top             =   720
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Shape sha 
         BackColor       =   &H00000000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000040C0&
         FillStyle       =   0  'Solid
         Height          =   975
         Index           =   0
         Left            =   0
         Top             =   0
         Visible         =   0   'False
         Width           =   11505
      End
   End
   Begin VB.VScrollBar vs 
      Height          =   3975
      Left            =   11520
      TabIndex        =   1
      Top             =   0
      Width           =   285
   End
   Begin VB.Label lblIDExpediente 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      Height          =   195
      Left            =   11520
      TabIndex        =   0
      Top             =   3690
      Visible         =   0   'False
      Width           =   180
   End
End
Attribute VB_Name = "cGenerado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const strModulo As String = "cGenerado"
Public intCodigoExpediente As Integer
Private bolEjecutandoConsulta As Boolean
Private bolAsignado As Boolean
Public Event EliminaDocumento(CodigoDocumento As Integer)
Public Event GrabaDocumento()

Public Event AgregaEscrito(CodigoExpediente As Integer, CodigoDocumento As Integer)

Public Property Let CodigoExpediente(ByVal intValor As Integer)
    lblIDExpediente.Caption = intValor
End Property

Public Property Get CodigoExpediente() As Integer
    CodigoExpediente = lblIDExpediente.Caption
End Property

Private Sub cmdAgrega_Click(Index As Integer)

    Dim frmEscritos As frmEscritos
    Set frmEscritos = New frmEscritos
    frmEscritos.lblCodigo.Caption = Val(lblCodigo(Index).Caption)
    frmEscritos.MuestraEscrito intCodigoExpediente, Val(lblCodigo(Index).Caption)
    
    frmEscritos.Show vbModal
    
End Sub

Private Sub CmdElimina_Click(Index As Integer)
    RaiseEvent EliminaDocumento(Val(lblCodigo.Caption))
End Sub

Private Sub txtDetalle_Change(Index As Integer)
    
    If bolEjecutandoConsulta = True Then Exit Sub
    lblModificado(Index).Caption = "1"
    
End Sub

Private Sub txtFecha_CallbackKeyDown(Index As Integer, ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

    If bolEjecutandoConsulta = True Then Exit Sub
    lblModificado(Index).Caption = "1"
    
End Sub

Private Sub txtFecha_Change(Index As Integer)

    If bolEjecutandoConsulta = True Then Exit Sub
    lblModificado(Index).Caption = "1"
    
End Sub

'Public Property Get Fecha() As String
'    If IsNull(txtFecha.Value) = True Then
'        Fecha = ""
'    Else
'        Fecha = txtFecha.Value
'    End If
'
'End Property
'Public Property Let Fecha(ByVal strValor As String)
'    If Trim$(strValor) = "" Then
'        txtFecha.Value = Null
'    Else
'        txtFecha.Value = strValor
'    End If
'End Property
'
'Public Property Get Detalle() As String
'    Detalle = txtDetalle.Text
'End Property
'
'Public Property Let Detalle(ByVal strValor As String)
'    txtDetalle.Text = strValor
'End Property

Private Sub UserControl_Initialize()
    bolEjecutandoConsulta = False
End Sub

Private Sub UserControl_InitProperties()
    m_ScrollBarStyle = m_def_ScrollBarStyle
End Sub

Private Sub UserControl_Resize()
    fra.Move 0, 0, UserControl.Width - vs.Width
    
    txtDetalle(0).Move txtDetalle(0).Left, 0, fra.Width - txtDetalle(0).Left
    vs.Move fra.Left + fra.Width, 0, 285, UserControl.Height
    sha(0).Move 0, 0, fra.Width
    
End Sub


Public Property Get Desabilitado() As Boolean
    Desabilitado = UserControl.Enabled
End Property

Public Property Let Desabilitado(ByVal strValor As Boolean)
    UserControl.Enabled = strValor
End Property

Public Sub EjecutaConsulta(intCodigo As Integer)
    
    On Error GoTo ControlErrores
    bolEjecutandoConsulta = True
    Dim strSql As String, I As Integer
    
    intCodigoExpediente = intCodigo
    
    strSql = "SELECT Generados.codigo, Generados.idtipo, " & _
    "Generados.detalle, Generados.fecha, TipoDocGenerado.nombre As Tipo " & _
    "FROM Generados " & _
    "LEFT JOIN TipoDocGenerado ON Generados.idtipo = TipoDocGenerado.codigo " & _
    "WHERE Generados.idexpediente = " & intCodigo
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset
    Set objConexion = New ClsConexion
    
    
    Set Rs = objConexion.Consulta(strSql)
    
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        
        For I = 0 To Rs.RecordCount - 1
            AgregaControles I
            lblCodigo(I).Caption = Rs!Codigo
            lblIDTipo(I).Caption = Rs!IDtipo
            lblTipo(I).Caption = Rs!Tipo
            If IsNull(Rs!Fecha) Then
                txtFecha(I).Value = Null
            Else
                txtFecha(I).Value = Rs!Fecha
            End If
            txtDetalle(I).Text = "" & Rs!detalle
            Rs.MoveNext
            
        Next I
        
    End If
    
    Set objConexion = Nothing
    
    
    Scrolls
    
    bolEjecutandoConsulta = False
    Exit Sub
    
ControlErrores:
    
    Set objConexion = Nothing
    
    MostrarError Err, strModulo, "EjecutaConsulta"
    
End Sub

Public Sub ActualizaDocumento(bytAccion As Byte, intIDTipo As Integer, strTipo As String, _
    intIDExpediente As Integer, strDetalle As String, _
    strFecha As String, intCodigo As Integer)
    
    On Error GoTo ControlErrores
    
    Dim strSql As String
    Dim objConexion As ClsConexion, objFunciones As ClsFunciones, Rs As ADODB.Recordset, strFecha_ As String
    Set objConexion = New ClsConexion
    Set objFunciones = New ClsFunciones
    strFecha_ = strFecha
    
    If Trim(strFecha) = "" Then
        strFecha = "NULL"
    ElseIf Trim(strFecha) <> "" Then
        strFecha = "'" & strFecha & "'"
    End If
    
    If bytAccion = 1 Then
        
        strSql = "Insert Into Generados (idtipo?, idexpediente?)"
        strSql = objFunciones.Prm(strSql, intIDTipo, intIDExpediente)
        
        objConexion.EjecutarConectados
        objConexion.CmConectado.CommandText = strSql
        objConexion.CmConectado.Execute
        
        objConexion.CmConectado.CommandText = "SELECT SCOPE_IDENTITY() AS CODIGO"
        Set Rs = objConexion.CmConectado.Execute
        
        objFunciones.Espera (0.1)
        
        If Rs.RecordCount <> 0 Then
            intCodigo = 0 & Rs!Codigo
        End If
        
        Dim intCantidad As Integer
        intCantidad = lblCodigo.Count
        
        AgregaControles intCantidad
        lblCodigo(intCantidad).Caption = intCodigo
        lblIDTipo(intCantidad).Caption = intIDTipo
        lblTipo(intCantidad).Caption = strTipo
        If Trim$(strFecha_) = "" Then
            txtFecha(intCantidad).Value = Null
        Else
            txtFecha(intCantidad).Value = strFecha_
        End If
        txtDetalle(intCantidad).Text = strDetalle
        
        Scrolls
        
        
    ElseIf bytAccion = 2 Then
        
        strSql = "Update Generados Set detalle = '?', fecha = ? Where Codigo = ?"
        strSql = objFunciones.Prm(strSql, strDetalle, strFecha, intCodigo)
        objConexion.Actualizacion (strSql)
        
    End If
    
    
    Set objConexion = Nothing
    
    Exit Sub
ControlErrores:
    Set objConexion = Nothing
    MostrarError Err, strModulo, "ActualizaDocumento"
    
End Sub



Private Sub AgregaControles(ByRef I As Integer)
    If I = 0 Then
        sha(I).Visible = True
        lblTipo(I).Visible = True
        lblFecha(I).Visible = True
        txtFecha(I).Visible = True
        txtDetalle(I).Visible = True
        cmdAgrega(I).Visible = True
        CmdElimina(I).Visible = True
        
    Else
        Dim intAlto As Integer
        intAlto = sha(0).Height
        
        Load sha(I)
        With sha(I)
            .Top = sha(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
        Load lblCodigo(I)
        With lblCodigo(I)
            .Top = lblCodigo(I - 1).Top + intAlto + 20
            .Visible = False
        End With
        
        Load lblModificado(I)
        With lblModificado(I)
            .Top = lblModificado(I - 1).Top + intAlto + 20
            .Caption = "0"
            .ToolTipText = "0"
            .ZOrder
            .Visible = True
        End With
        
        Load lblIDTipo(I)
        With lblIDTipo(I)
            .Top = lblIDTipo(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
        Load lblTipo(I)
        With lblTipo(I)
            .Top = lblTipo(I - 1).Top + intAlto + 20
            .ZOrder
            .Visible = True
        End With
        
        Load lblFecha(I)
        With lblFecha(I)
            .Top = lblFecha(I - 1).Top + intAlto + 20
            .ZOrder
            .Visible = True
        End With
        
        Load txtFecha(I)
        With txtFecha(I)
            .Top = txtFecha(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
        Load txtDetalle(I)
        With txtDetalle(I)
            .Top = txtDetalle(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
        Load cmdAgrega(I)
        With cmdAgrega(I)
            .Top = cmdAgrega(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
        
        Load CmdElimina(I)
        With CmdElimina(I)
            .Top = CmdElimina(I - 1).Top + intAlto + 20
            .Visible = True
        End With
        
    End If
End Sub

Private Sub Scrolls()
    Dim I As Integer
    With vs
        .Min = 0
        .SmallChange = 100
        .LargeChange = 350
        .ZOrder 0
    End With
    Dim intAlto As Integer
    For I = 0 To sha.Count - 1
        intAlto = intAlto + sha(0).Height + 20
    Next I
    
    vs.Max = intAlto
End Sub


Private Sub vs_Change()
    fra.Top = -vs.Value
End Sub
Public Sub Graba()
    Dim strFecha  As String, I As Integer
    For I = 0 To sha.Count - 1
        If Trim$(lblModificado(I).Caption) = "1" Then
            strFecha = "" & txtFecha(I).Value
            ActualizaDocumento 2, 0, "", 0, txtDetalle(I).Text, strFecha, lblCodigo(I).Caption
            lblModificado(I).Caption = "0"
        End If
    Next I
    
End Sub
