VERSION 5.00
Begin VB.UserControl cCbo 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BackStyle       =   0  'Transparent
   ClientHeight    =   4860
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6585
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   ScaleHeight     =   4860
   ScaleWidth      =   6585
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
      Left            =   225
      TabIndex        =   0
      Top             =   1050
      Width           =   1815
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
      TabIndex        =   10
      Top             =   0
      Width           =   1965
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
      Left            =   4725
      TabIndex        =   9
      Top             =   3300
      Width           =   90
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
      TabIndex        =   8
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
      TabIndex        =   7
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
      TabIndex        =   6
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
      TabIndex        =   5
      Top             =   2025
      Width           =   45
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
      TabIndex        =   4
      Top             =   2025
      Width           =   45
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
      Left            =   4455
      TabIndex        =   3
      Tag             =   "Dato"
      Top             =   1875
      Width           =   105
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
      Left            =   4680
      TabIndex        =   2
      Top             =   2610
      Width           =   90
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
      Left            =   5310
      TabIndex        =   1
      Top             =   2745
      Width           =   90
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
Public Enum ECboTabla
    comboRegion = 1
    comboProvincia
    comboDistrito
    comboExpediente
    comboDocumento
    comboDocumentoGenerado
    comboArea
    comboSubArea
    comboEstado
    
    comboUsuarioResponsable
    comboUsuarioPorAreaSubArea
    comboUsuarioParaMensaje
    
    comboProcedencia
    comboMateria
    comboSubMateria
    comboPrivilegio
    
    'Otros
    comboProfesion
    comboEstadoCivil
    comboCargo
    comboContrato
    comboTipoTelefono
    comboCodigoPais
    comboCodigoTelefonico
    
End Enum

Private Ya As Boolean
Private objFunciones As ClsFunciones
Private I As Integer

Dim arrDatos1() As String
Dim arrDatos2() As String
Dim arrDatos3() As String

Event Click()

Public CantidadDatosOpcionales As Byte
Public PorDefecto As Boolean
Public HabilitarManualmente As Boolean

Private bolRetroceso As Boolean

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
    
    
    Set Rs = objConexion.Consulta(strConsulta)
    
    cbo.Clear
    
    cbo.AddItem ""
    
    cbo.ItemData(cbo.NewIndex) = 0
    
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
            
            cbo.AddItem "" & Rs(1)
            cbo.ItemData(cbo.NewIndex) = "" & Rs(0)
            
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
    
    If cbo.ListCount <= 0 Then
        cbo.Enabled = False
    Else
        If intDefecto > 0 Then
            cbo.ListIndex = intDefecto
        Else
            cbo.ListIndex = 0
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
        objFunciones.unCombo_Change cbo.Text, cbo
        YaEstoy = False
    End If
    Err = 0
    If cbo.ListIndex <> -1 Then LblID.Caption = cbo.ItemData(cbo.ListIndex)
    
    
    
End Sub


Private Sub Cbo_Click()
    
    If Ya = False Then Exit Sub
    If cbo.ListIndex = -1 Then Exit Sub
    lblCodigoAnterior.Caption = Val(LblID.Caption)
    LblID.Caption = cbo.ItemData(cbo.ListIndex)
    
    lblNombre.Caption = " " & cbo.Text
    lblNombre.ToolTipText = cbo.Text
    cbo.ToolTipText = cbo.Text
    
    If CantidadDatosOpcionales >= 1 Then
        lblDato1.Caption = arrDatos1(cbo.ListIndex)
    End If
    If CantidadDatosOpcionales >= 2 Then
        lblDato2.Caption = arrDatos2(cbo.ListIndex)
    End If
    If CantidadDatosOpcionales >= 3 Then
        lblDato3.Caption = arrDatos3(cbo.ListIndex)
    End If
    
    If bolRetroceso = False Then
        RaiseEvent Click
    End If
    
End Sub

Private Sub Cbo_GotFocus()
    Call objFunciones.DespliegaComboBox(cbo.hwnd)
End Sub

Private Sub Cbo_KeyDown(KeyCode As Integer, Shift As Integer)
    objFunciones.unCombo_KeyDown KeyCode
    If cbo.ListIndex <> -1 Then LblID.Caption = cbo.ItemData(cbo.ListIndex)
End Sub

Private Sub Cbo_KeyPress(KeyAscii As Integer)
    objFunciones.unCombo_KeyPress KeyAscii
End Sub

Private Sub Cbo_LostFocus()
    objFunciones.unCombo_Change cbo.Text, cbo, True
    
    If HabilitarManualmente = False Then Exit Sub
    Habilitar = False
End Sub

Private Sub Cbo_Validate(Cancel As Boolean)
    If Trim(cbo.Text) = "" Then
        LblID.Caption = 0
        lblNombre.Caption = ""
        lblNombre.ToolTipText = ""
        cbo.ToolTipText = ""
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
    cbo.Move 0, 0, UserControl.Width
    lblNombre.Move 0, 0, UserControl.Width, cbo.Height
End Sub

Private Sub UserControl_Terminate()
    
    Set objFunciones = Nothing
    Erase arrDatos1()
    Erase arrDatos2()
    Erase arrDatos3()
    
End Sub

Public Sub EjecutaConsulta(ETabla As ECboTabla)
    
    Erase arrDatos1()
    Erase arrDatos2()
    Erase arrDatos3()
    
    Dim strSql As String
    
    Dim bytBaseDeDatos As Byte
    
    If ETabla = comboRegion Then
        strSql = "SELECT ubiregion AS codigo, region AS nombre FROM Ubigeo " & _
        "WHERE ubiprovincia = 0 ORDER BY region"
    ElseIf ETabla = comboProvincia Then
        strSql = "SELECT ubiprovincia As codigo, provincia AS nombre FROM Ubigeo " & _
        "WHERE (ubidistrito = 0) AND (ubiprovincia > 0) And ubiregion = " & Val(lblID1.Caption) & _
        " ORDER BY ubiregion, provincia"
    ElseIf ETabla = comboDistrito Then
        strSql = "Select ubidistrito AS codigo, distrito AS nombre From Ubigeo " & _
        "Where (ubidistrito > 0) And ubiregion = " & Val(lblID1.Caption) & _
        "And ubiprovincia = " & Val(lblID2.Caption) & " Order By ubiregion, ubiprovincia, distrito"
    ElseIf ETabla = comboDocumento Then
        strSql = "SELECT codigo, nombre FROM TipoDocumento ORDER BY nombre "
    ElseIf ETabla = comboMateria Then
        strSql = "SELECT codigo, nombre FROM TipoMateria ORDER BY nombre "
    ElseIf ETabla = comboSubMateria Then
        strSql = "SELECT codigo, nombre FROM SubMateria Order By nombre "
    ElseIf ETabla = comboEstado Then
        strSql = "SELECT codigo, nombre FROM Estado ORDER BY nombre "
    ElseIf ETabla = comboProcedencia Then
        strSql = "SELECT codigo, nombre FROM Procedencia ORDER BY nombre "
    ElseIf ETabla = comboUsuarioResponsable Then
        strSql = "SELECT Personal.codigo AS codigo, " & _
        "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS nombre " & _
        "FROM Personal Where asignacionexpediente = '1' ORDER BY Personal.idarea, Personal.orden "
    ElseIf ETabla = comboDocumentoGenerado Then
        strSql = "SELECT codigo, nombre FROM TipoDocGenerado Order BY nombre "
    ElseIf ETabla = comboExpediente Then
        strSql = "SELECT codigo, nombre, expediente FROM TipoExpediente ORDER BY nombre "
        CantidadDatosOpcionales = 1
    ElseIf ETabla = comboArea Then
        strSql = "SELECT codigo, nombre FROM Area ORDER BY nombre "
    ElseIf ETabla = comboSubArea Then
        If Val(lblID1.Caption) > 0 Then
            strSql = "SELECT codigo, nombre, idarea FROM TipoArea Where idarea = " & _
            Val(lblID1.Caption) & " Order BY nombre "
        ElseIf Val(lblID1.Caption) = 0 Then
            strSql = "SELECT codigo, nombre, idarea FROM TipoArea Order BY nombre "
        End If
        CantidadDatosOpcionales = 1
    ElseIf ETabla = comboUsuarioParaMensaje Then
        strSql = "SELECT Personal.codigo AS codigo, " & _
        "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom AS nombre, ip as ip " & _
        "FROM Personal Where fechaultimoacceso >= GETDATE() -1 ORDER BY Personal.idarea, Personal.orden "
        CantidadDatosOpcionales = 1
    ElseIf ETabla = comboUsuarioPorAreaSubArea Then
        If Val(lblID1.Caption) > 0 And Val(lblID2.Caption) = 0 Then
            strSql = "Select Personal.codigo AS codigo, " & _
            "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom As nombre, Personal.idarea, " & _
            "Personal.idsubarea From Personal " & _
            "Where Personal.idarea = " & Val(lblID1.Caption) & " ORDER BY Personal.orden "
        ElseIf Val(lblID1.Caption) > 0 And Val(lblID2.Caption) > 0 Then
            strSql = "Select Personal.codigo AS codigo, " & _
            "Personal.nombre + ' ' + Personal.apellidop + ' ' + Personal.apellidom As nombre, Personal.idarea, " & _
            "Personal.idsubarea From Personal " & _
            "Where Personal.idarea = " & Val(lblID1.Caption) & " And " & _
            "Personal.idsubarea = " & Val(lblID2.Caption) & " Order By Personal.orden "
        End If
        CantidadDatosOpcionales = 2
    ElseIf ETabla = comboPrivilegio Then
        strSql = "SELECT codigo, nombre FROM Privilegio Order BY nombre "
        'Otros
    ElseIf ETabla = comboProfesion Then
        strSql = "SELECT codigo, nombre FROM Profesion ORDER BY nombre"
    ElseIf ETabla = comboEstadoCivil Then
        strSql = "SELECT codigo, nombre FROM EstadoCivil ORDER BY nombre"
    ElseIf ETabla = comboCargo Then
        strSql = "Select codigo, nombre From Cargo Order By nombre"
    ElseIf ETabla = comboContrato Then
        strSql = "Select codigo, nombre From Contrato Order By nombre"
    ElseIf ETabla = comboTipoTelefono Then
        strSql = "SELECT codigo, nombre, defecto FROM TipoTelefono ORDER BY nombre"
        
    ElseIf ETabla = comboCodigoPais Then
        CantidadDatosOpcionales = 1
        strSql = "Select codigo , nombre, codigopais, defecto From CodigoPais Order By nombre"
    ElseIf ETabla = comboCodigoTelefonico Then
        strSql = "SELECT codigo, nombre, codigoarea, defecto FROM CodigoTelefono Where " & _
        "idpais = " & Val(lblID1.Caption) & " Order By nombre "
        CantidadDatosOpcionales = 1
        
    End If
    
    LlenarRegistros strSql, 1
    
End Sub

Public Property Get Codigo() As Long
    Codigo = Val(LblID.Caption)
End Property
Public Property Let Codigo(ByVal vNewValue As Long)
    LblID.Caption = vNewValue
    For I = 0 To cbo.ListCount - 1
        If cbo.ItemData(I) = vNewValue Then
            cbo.ListIndex = I
            Exit For
        End If
    Next I
End Property

Public Property Get Nombre() As String
    Nombre = cbo.Text
End Property
Public Property Let Nombre(ByVal vNewValue As String)
    cbo.Text = vNewValue
    lblNombre.Caption = vNewValue
    
End Property


Public Property Get Habilitar() As Boolean
    'Desabilitar = UserControl.Enabled
    Habilitar = cbo.Visible
End Property

Public Property Let Habilitar(ByVal vNewValue As Boolean)
    'UserControl.Enabled = vNewValue
    If vNewValue = False Then
        cbo.Visible = False
        lblNombre.Visible = True
    ElseIf vNewValue = True Then
        cbo.Visible = True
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
    cbo.ToolTipText = ""
    cbo.Clear
End Sub

Public Sub Ancho(varAncho As Long)
    objFunciones.AnchoComboBox cbo, varAncho
End Sub

Public Property Get BackColor() As OLE_COLOR
    BackColor = cbo.BackColor
End Property

Public Property Let BackColor(ByVal vNewValue As OLE_COLOR)
    cbo.BackColor = vNewValue
    lblNombre.BackColor = vNewValue
    PropertyChanged "BackColor"
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = cbo.ForeColor
End Property

Public Property Let ForeColor(ByVal vNewValue As OLE_COLOR)
    cbo.ForeColor = vNewValue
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
    cbo.BackColor = PropBag.ReadProperty("BackColor", &H40&)
    cbo.ForeColor = PropBag.ReadProperty("ForeColor", &HFFFFFF)
    
    Set cbo.Font = PropBag.ReadProperty("Fuente", Ambient.Font)
    Set lblNombre.Font = PropBag.ReadProperty("Fuente", Ambient.Font)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("BackColor", cbo.BackColor, &H40&)
    Call PropBag.WriteProperty("ForeColor", cbo.ForeColor, &HFFFFFF)
    Call PropBag.WriteProperty("Fuente", cbo.Font, Ambient.Font)
    Call PropBag.WriteProperty("Fuente", lblNombre.Font, Ambient.Font)
End Sub

Public Property Get Fuente() As Font
    Set Fuente = cbo.Font
End Property

Public Property Set Fuente(ByVal vNewValue As Font)
    Set cbo.Font = vNewValue
    Set lblNombre.Font = vNewValue
    PropertyChanged "Font"
End Property
