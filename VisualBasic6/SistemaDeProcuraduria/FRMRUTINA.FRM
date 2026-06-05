VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmRutina 
   Caption         =   "Form1"
   ClientHeight    =   1635
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3720
   LinkTopic       =   "Form1"
   ScaleHeight     =   1635
   ScaleWidth      =   3720
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&PRUEBA"
      Height          =   375
      Left            =   600
      TabIndex        =   0
      Top             =   840
      Width           =   2535
   End
   Begin MSAdodcLib.Adodc Adotab2 
      Height          =   330
      Left            =   120
      Top             =   360
      Visible         =   0   'False
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   3
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "DSN=Dispensas"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "Dispensas"
      OtherAttributes =   ""
      UserName        =   "Dispensas"
      Password        =   "JMVA"
      RecordSource    =   "Select * from prueba"
      Caption         =   "Adodc2"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc Adotab1 
      Height          =   330
      Left            =   120
      Top             =   0
      Visible         =   0   'False
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   3
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "DSN=Dispensas"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "Dispensas"
      OtherAttributes =   ""
      UserName        =   "Dispensas"
      Password        =   "JMVA"
      RecordSource    =   "select * from Ofi_tram"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmRutina"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
  ' Tabla maestro
  Me.Adotab1.Refresh
  Me.Adotab1.Recordset.MoveFirst
  ' Tabla Esclavo
  Me.Adotab2.Refresh
  Me.Adotab2.Recordset.MoveFirst
  Do While Not Me.Adotab1.Recordset.EOF
   Me.Adotab2.Recordset.MoveFirst
   Do While Not Me.Adotab2.Recordset.EOF
     If UCase(Trim(Me.Adotab1.Recordset.Fields(0))) = UCase(Trim(Me.Adotab2.Recordset.Fields(0))) Then
       Conectar "Update Ofi_tram set C='1' where A='" & UCase(Trim(Me.Adotab1.Recordset.Fields(0))) & "'"
     End If
     Me.Adotab2.Recordset.MoveNext
   Loop
   
   Me.Adotab1.Recordset.MoveNext
  Loop
  
  Me.Adotab1.Refresh
  Me.Adotab2.Refresh
  MsgBox "fINAL DE reGISTRO"
End Sub
