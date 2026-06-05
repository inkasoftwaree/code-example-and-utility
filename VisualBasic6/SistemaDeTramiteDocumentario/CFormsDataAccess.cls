VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CFormsDataAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private DataForm As Form
Private m_EventsHandler As CEventsHandler
Public Sub Constructor(pEventsHandler As CEventsHandler)
    Set m_EventsHandler = pEventsHandler
End Sub
Public Function OpenForm(FormName As String)
    
    Set DataForm = Forms.Add(FormName)
    Dim arrArgumentos
    'arrArgumentos
    '// Detalles de carga en el formulario
    '// ...
    '// configura el formulario según parámetros en Param()...
    '// lo que sea, no importa
    '...
    '//EH Implementación
    On Error Resume Next
    Set DataForm.EventsHandler = m_EventsHandler
    On Error GoTo 0
    '//muestra el dialogo
    DataForm.Show 1
    
    Unload DataForm
    
    
End Function
Public Function OpenBusca(FormName As String, lbl As Label)
    Set DataForm = Forms.Add(FormName)
    Dim arrArgumentos
    'arrArgumentos
    '// Detalles de carga en el formulario
    '// ...
    '// configura el formulario según parámetros en Param()...
    '// lo que sea, no importa
    '...
    '//EH Implementación
    On Error Resume Next
    Set DataForm.EventsHandler = m_EventsHandler
    On Error GoTo 0
    '//muestra el dialogo
    Set DataForm.lblCriterio = lbl
    DataForm.Show 1
    Unload DataForm
End Function

Public Function Abrir(FormName As String, ETabla As ETipoTabla, Optional bolEscoje As Boolean = False)
    Set DataForm = Forms.Add(FormName)
    Dim arrArgumentos
    'arrArgumentos
    '// Detalles de carga en el formulario
    '// ...
    '// configura el formulario según parámetros en Param()...
    '// lo que sea, no importa
    '...
    '//EH Implementación
    On Error Resume Next
    Set DataForm.EventsHandler = m_EventsHandler
    On Error GoTo 0
    '//muestra el dialogo
    DataForm.ActualizaTabla ETabla, bolEscoje
    DataForm.Show 1
    Unload DataForm
End Function

Private Sub Class_Terminate()
    '//EH Implementación
    Set m_EventsHandler = Nothing
End Sub



