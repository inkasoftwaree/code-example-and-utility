VERSION 5.00
Begin VB.UserControl cCbo 
   BackStyle       =   0  'Transparent
   ClientHeight    =   2415
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2760
   BeginProperty Font 
      Name            =   "Arial Black"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   2415
   ScaleWidth      =   2760
   Begin VB.ComboBox Cbo 
      BackColor       =   &H00000040&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   0
      TabIndex        =   0
      Top             =   600
      Width           =   2190
   End
   Begin VB.Label lblID2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1875
      TabIndex        =   10
      Top             =   2025
      Width           =   90
   End
   Begin VB.Label lblID1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1725
      TabIndex        =   9
      Top             =   2025
      Width           =   90
   End
   Begin VB.Label LblID 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2025
      TabIndex        =   8
      Tag             =   "Dato"
      Top             =   2025
      Width           =   105
   End
   Begin VB.Label lblDato1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   900
      TabIndex        =   7
      Top             =   2025
      Width           =   45
   End
   Begin VB.Label lblDato2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1050
      TabIndex        =   6
      Top             =   2025
      Width           =   45
   End
   Begin VB.Label lblDato3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1200
      TabIndex        =   5
      Top             =   2025
      Width           =   45
   End
   Begin VB.Label lblDato4 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1350
      TabIndex        =   4
      Top             =   2025
      Width           =   45
   End
   Begin VB.Label lblDato5 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   1500
      TabIndex        =   3
      Top             =   2025
      Width           =   45
   End
   Begin VB.Label lblCodigoAnterior 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0FF&
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   2175
      TabIndex        =   2
      Top             =   2025
      Width           =   90
   End
   Begin VB.Label lblNombre 
      BackColor       =   &H00000040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   1965
   End
End
Attribute VB_Name = "cCbo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Base 0
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
' Utilizaremos el mensaje CB_ADDSTRING con la función SendMessage
Private Const CB_ADDSTRING = &H143

Private Ya As Boolean
Private objFunciones As ClsFunciones
Private I As Integer

Dim arrDatos1() As String
Dim arrDatos2() As String
Dim arrDatos3() As String

Event Click()
Event KeyDown(KeyCode As Integer)

Public CantidadDatosOpcionales As Byte
Public PorDefecto As Boolean
Public HabilitarManualmente As Boolean

Private bolRetroceso As Boolean

Public Enum EComboTabla
    comboExpediente
    comboRegion
    comboProvincia
    comboDistrito
    comboMateria
    comboJuzgado
    comboFiscalia
    comboNaturaleza
    comboEstado
    comboProceso
    comboTipoPrograma
End Enum

'Tipo de datos por defecto

Public Property Get Dato1() As String
    Dato1 = lblDato1.Caption
End Property

Public Property Get Dato2() As String
    Dato2 = lblDato2.Caption
End Property

Public Property Get Dato3() As String
    Dato3 = lblDato3.Caption
End Property

Private Sub LlenarRegistros(strConsulta As String, bytBaseDeDatos As Byte)
    
    
    Dim objConexion As ClsConexion, Rs As ADODB.Recordset, I As Integer, intDefecto As Integer
    Set objConexion = New ClsConexion
    
    If bytBaseDeDatos = 1 Then
        Set Rs = objConexion.Consulta(strConsulta)
    ElseIf bytBaseDeDatos = 2 Then

    End If
    Cbo.Clear
    
    Cbo.AddItem ""
    
    Cbo.ItemData(Cbo.NewIndex) = 0
    
    If CantidadDatosOpcionales >= 1 Then
        ReDim Preserve arrDatos1(0)
        arrDatos1(0) = ""
    End If
    
    If CantidadDatosOpcionales >= 2 Then
        ReDim Preserve arrDatos2(0)
        arrDatos2(0) = ""
    End If
    
    If CantidadDatosOpcionales >= 3 Then
        ReDim Preserve arrDatos3(0)
        arrDatos3(0) = ""
    End If
    
    If Rs.RecordCount <> 0 Then
        Rs.MoveFirst
        For I = 1 To Rs.RecordCount
            
            'SendMessage Cbo.hwnd, CB_ADDSTRING, 0, ByVal Trim$("" & Rs(1))
            
            Cbo.AddItem "" & Rs(1)
            Cbo.ItemData(Cbo.NewIndex) = "" & Rs(0)
            
            If PorDefecto = True Then
                If Rs!Defecto = "1" Then
                    intDefecto = I
                End If
            End If
            
            If CantidadDatosOpcionales >= 1 Then
                ReDim Preserve arrDatos1(I)
                arrDatos1(I) = "" & Rs(2)
            End If
            
            If CantidadDatosOpcionales >= 2 Then
                ReDim Preserve arrDatos2(I)
                arrDatos2(I) = "" & Rs(3)
            End If
            
            If CantidadDatosOpcionales >= 3 Then
                ReDim Preserve arrDatos3(I)
                arrDatos3(I) = "" & Rs(4)
            End If
            
            Rs.MoveNext
            
        Next I
    End If
    
    If Cbo.ListCount <= 0 Then
        Cbo.Enabled = False
    Else
        If intDefecto > 0 Then
            Cbo.ListIndex = intDefecto
        Else
            Cbo.ListIndex = 0
        End If
    End If
    
    Set objConexion = Nothing
    
End Sub

Private Sub Cbo_Change()
    If Ya = False Then Exit Sub
    Static YaEstoy As Boolean
    On Local Error Resume Next
    If Not YaEstoy Then
        YaEstoy = True
        objFunciones.UnCombo_Change Cbo.Text, Cbo
        YaEstoy = False
    End If
    Err = 0
    If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
End Sub


Private Sub cbo_Click()
    
    If Ya = False Then Exit Sub
    If Cbo.ListIndex = -1 Then Exit Sub
    lblCodigoAnterior.Caption = Val(LblID.Caption)
    LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
    
    lblNombre.Caption = " " & Cbo.Text
    lblNombre.ToolTipText = Cbo.Text
    Cbo.ToolTipText = Cbo.Text
    
    If CantidadDatosOpcionales >= 1 Then
        lblDato1.Caption = arrDatos1(Cbo.ListIndex)
    End If
    If CantidadDatosOpcionales >= 2 Then
        lblDato2.Caption = arrDatos2(Cbo.ListIndex)
    End If
    If CantidadDatosOpcionales >= 3 Then
        lblDato3.Caption = arrDatos3(Cbo.ListIndex)
    End If
    
    If bolRetroceso = False Then
        RaiseEvent Click
    End If
    
End Sub

Private Sub Cbo_GotFocus()
    Call objFunciones.DespliegaComboBox(Cbo.hwnd)
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer, Shift As Integer)
    objFunciones.unCombo_KeyDown KeyCode
    If Cbo.ListIndex <> -1 Then LblID.Caption = Cbo.ItemData(Cbo.ListIndex)
    RaiseEvent KeyDown(KeyCode)
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
    objFunciones.unCombo_KeyPress KeyAscii
    
End Sub

Private Sub Cbo_LostFocus()
    objFunciones.UnCombo_Change Cbo.Text, Cbo, True
    
    If HabilitarManualmente = False Then Exit Sub
    Habilitar = False
End Sub

Private Sub Cbo_Validate(Cancel As Boolean)
    If Trim(Cbo.Text) = "" Then
        LblID.Caption = 0
        lblNombre.Caption = ""
        lblNombre.ToolTipText = ""
        Cbo.ToolTipText = ""
    End If
End Sub

Private Sub lblNombre_DblClick()
    If HabilitarManualmente = False Then Exit Sub
    Habilitar = True
End Sub

Private Sub UserControl_Initialize()
    
    Ya = False
    'Tecla = True
    Set objFunciones = New ClsFunciones
    Ya = True
    CantidadDatosOpcionales = 0
    PorDefecto = False
    bolRetroceso = False
    HabilitarManualmente = False
    
End Sub


Private Sub UserControl_Resize()
    Cbo.Move 0, 0, UserControl.Width
    lblNombre.Move 0, 0, UserControl.Width, Cbo.Height
End Sub

Private Sub UserControl_Terminate()
    
    Set objFunciones = Nothing
    Erase arrDatos1()
    Erase arrDatos2()
    Erase arrDatos3()
    
End Sub

Public Sub EjecutaConsulta(ETabla As EComboTabla)
    
    Erase arrDatos1()
    Erase arrDatos2()
    Erase arrDatos3()
    
    Dim strSQL As String
    
    Dim bytBaseDeDatos As Byte
    
    If ETabla = comboExpediente Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Tipo ORDER BY nombre"
    ElseIf ETabla = comboRegion Then
        bytBaseDeDatos = 1
        strSQL = "SELECT ubiregion AS codigo, region AS nombre FROM UbigeoP " & _
        "WHERE provincia IS NULL ORDER BY region"
    ElseIf ETabla = comboProvincia Then
        bytBaseDeDatos = 1
        strSQL = "SELECT ubiprovincia AS codigo, provincia AS nombre FROM UbigeoP " & _
        "WHERE (distrito IS NULL) AND (ubiprovincia > 0) AND ubiregion = " & Val(lblID1.Caption) & " ORDER BY provincia"
    ElseIf ETabla = comboDistrito Then
        bytBaseDeDatos = 1
        strSQL = "SELECT ubidistrito AS codigo , distrito AS nombre FROM UbigeoP " & _
        "WHERE (ubidistrito > 0) AND ubiregion = " & Val(lblID1.Caption) & _
        " AND ubiprovincia = " & Val(lblID2.Caption) & " ORDER BY distrito"
    ElseIf ETabla = comboMateria Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Materia ORDER BY nombre "
    ElseIf ETabla = comboJuzgado Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Juzgado ORDER BY nombre "
    ElseIf ETabla = comboFiscalia Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Fiscalia ORDER BY nombre "
    ElseIf ETabla = comboNaturaleza Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Naturaleza ORDER BY nombre "
    ElseIf ETabla = comboEstado Then
        bytBaseDeDatos = 1
        
    ElseIf ETabla = comboProceso Then
        bytBaseDeDatos = 1
        strSQL = "SELECT codigo, nombre FROM Proceso WHERE idnaturaleza = " & Val(lblID1.Caption) & " ORDER BY nombre"
    ElseIf ETabla = comboTipoPrograma Then
        bytBaseDeDatos = 1
        strSQL = "Select codigo, nombre From TipoPrograma"
    End If
    
    LlenarRegistros strSQL, bytBaseDeDatos
    
    
End Sub

Public Property Get Codigo() As Long
    Codigo = Val(LblID.Caption)
End Property
Public Property Let Codigo(ByVal vNewValue As Long)
    LblID.Caption = vNewValue
    For I = 0 To Cbo.ListCount - 1
        If Cbo.ItemData(I) = vNewValue Then
            Cbo.ListIndex = I
            Exit For
        End If
    Next I
End Property

Public Property Get Nombre() As String
    Nombre = Cbo.Text
End Property
Public Property Let Nombre(ByVal vNewValue As String)
    Cbo.Text = vNewValue
    lblNombre.Caption = vNewValue
    
End Property


Public Property Get Habilitar() As Boolean
    'Desabilitar = UserControl.Enabled
    Habilitar = Cbo.Visible
End Property

Public Property Let Habilitar(ByVal vNewValue As Boolean)
    'UserControl.Enabled = vNewValue
    If vNewValue = False Then
        Cbo.Visible = False
        lblNombre.Visible = True
    ElseIf vNewValue = True Then
        Cbo.Visible = True
        lblNombre.Visible = False
    End If
End Property
Public Property Get ID1() As Double
    ID1 = Val(lblID1.Caption)
End Property
Public Property Let ID1(ByVal vNewValue As Double)
    lblID1.Caption = vNewValue
End Property

Public Property Get ID2() As Double
    ID2 = Val(lblID2.Caption)
End Property
Public Property Let ID2(ByVal vNewValue As Double)
    lblID2.Caption = vNewValue
End Property
Public Sub Borrar()
    LblID.Caption = 0
    lblNombre.Caption = ""
    Cbo.ToolTipText = ""
    Cbo.Clear
End Sub

Public Sub Ancho(varAncho As Long)
    objFunciones.AnchoComboBox Cbo, varAncho
End Sub

Public Property Get BackColor() As OLE_COLOR
    BackColor = Cbo.BackColor
End Property

Public Property Let BackColor(ByVal vNewValue As OLE_COLOR)
    Cbo.BackColor = vNewValue
    lblNombre.BackColor = vNewValue
    PropertyChanged "BackColor"
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = Cbo.ForeColor
End Property

Public Property Let ForeColor(ByVal vNewValue As OLE_COLOR)
    Cbo.ForeColor = vNewValue
    lblNombre.ForeColor = vNewValue
    PropertyChanged "ForeColor"
End Property

Public Property Get CodigoAnterior() As Integer
    CodigoAnterior = Val(lblCodigoAnterior.Caption)
End Property

Public Property Let CodigoAnterior(ByVal vNewValue As Integer)
    lblCodigoAnterior.Caption = vNewValue
End Property

Public Sub Retroceder()
    bolRetroceso = True
    Codigo = CodigoAnterior
    CodigoAnterior = 0
    bolRetroceso = False
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    
    Cbo.BackColor = PropBag.ReadProperty("BackColor", &H40&)
    Cbo.ForeColor = PropBag.ReadProperty("ForeColor", &HFFFFFF)
    
    Set Cbo.Font = PropBag.ReadProperty("Fuente", Ambient.Font)
    Set lblNombre.Font = PropBag.ReadProperty("Fuente", Ambient.Font)
    
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    
    Call PropBag.WriteProperty("BackColor", Cbo.BackColor, &H40&)
    Call PropBag.WriteProperty("ForeColor", Cbo.ForeColor, &HFFFFFF)
    Call PropBag.WriteProperty("Fuente", Cbo.Font, Ambient.Font)
    Call PropBag.WriteProperty("Fuente", lblNombre.Font, Ambient.Font)
    
End Sub

Public Property Get Fuente() As Font
    Set Fuente = Cbo.Font
End Property

Public Property Set Fuente(ByVal vNewValue As Font)
    
    Set Cbo.Font = vNewValue
    Set lblNombre.Font = vNewValue
    PropertyChanged "Font"
    
End Property


