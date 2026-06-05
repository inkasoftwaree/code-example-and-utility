VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsAccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'//CLASE DE RECONOCIMIENTO DE DATOS
'//Ejemplo: Jonatan A.
Option Explicit
Private Type Cl1
    Campo As String
    Variable As String
    Conforme As Boolean
    ActualizarEn As EAccion
End Type
Private TVar() As Cl1

Public Enum EAccion
    GrabaEdita = 0
    graba
    Editar
End Enum

Private Enum EConsulta
    Actualiza = 0
    ConsultaRapida
End Enum



Private sSq As String
Private contador As Integer
Private Cadena1 As String
Private Cadena2 As String
Private varAccion As Byte
Private varTabla As String
Private varCriterio As String
Private varCodigo As Double

Private ObjFunciones As ClsFunciones
Private Rs As ADODB.Recordset

'Para activar este evento, use RaiseEvent con la siguiente sintaxis:
'RaiseEvent fsdf[(arg1, arg2, ... , argn)]
Public Function Ejecuta() As Boolean 'ByRef Cnn As ADODB.Connection)
    Dim i As Integer
    Ejecuta = False
    If contador = -1 Then Exit Function
    Cadena1 = ""
    Cadena2 = ""
    For i = LBound(TVar) To UBound(TVar)
        If TVar(i).Conforme = False Then
            MsgBox ("Por favor ingrese el valor de " & TVar(i).Campo)
            GoTo 10:
        End If
        If varAccion = 1 Then
            If TVar(i).ActualizarEn = GrabaEdita Or TVar(i).ActualizarEn = graba Then
                Cadena1 = Cadena1 & TVar(i).Campo & ","
                Cadena2 = Cadena2 & TVar(i).Variable & ","
            End If
        ElseIf varAccion = 2 Then
            If TVar(i).ActualizarEn = GrabaEdita Or TVar(i).ActualizarEn = Editar Then
                Cadena1 = Cadena1 & TVar(i).Campo & " = " & TVar(i).Variable & ","
            End If
        End If
    Next i
    
    If Trim$(Cadena1) <> "" Then
        Cadena1 = Left(Cadena1, Len(Cadena1) - 1)
    End If
    
    If Trim$(Cadena2) <> "" Then
        Cadena2 = Left(Cadena2, Len(Cadena2) - 1)
    End If
    
    If varAccion = 1 Then
        sSq = "INSERT INTO " & varTabla & " (" & Cadena1 & ")" & " VALUES (" & Cadena2 & ")"
    ElseIf varAccion = 2 Then
        sSq = "UPDATE " & varTabla & " SET " & Cadena1
        If Trim(varCriterio) <> "" Then
            sSq = sSq & " WHERE " & varCriterio
        End If
    End If
    
    sSq = Replace(sSq, "Á", "A")
    sSq = Replace(sSq, "À", "A")
    sSq = Replace(sSq, "É", "E")
    sSq = Replace(sSq, "È", "E")
    sSq = Replace(sSq, "Í", "I")
    sSq = Replace(sSq, "Ì", "I")
    sSq = Replace(sSq, "Ó", "O")
    sSq = Replace(sSq, "Ò", "O")
    sSq = Replace(sSq, "Ú", "U")
    sSq = Replace(sSq, "Ù", "U")
    
    
    Dim ObjConexion As New ClsConexion, varResultado As Integer
    varResultado = ObjConexion.Actualizacion(sSq)
    
    Set Rs = ObjConexion.Consulta("SELECT SCOPE_IDENTITY() AS CODIGO")
    If Rs.RecordCount <> 0 Then
        varCodigo = 0 & Rs!CODIGO
        Ejecuta = True
    End If
    
10:
    Set ObjConexion = Nothing
End Function

Public Property Let Accion(ByVal varTbl As String, ByVal varAcc As EAccion)
    If varAccion < 0 Or varAccion > 2 Then Err.Raise 5
    varTabla = varTbl
    varAccion = varAcc
End Property

Public Property Let Variable(Optional ByVal sTipo As ETipoDato = Caracter, _
    Optional ByVal sCampo As String, Optional sRequerido As Boolean = False, _
    Optional sActualizaEn As EAccion = GrabaEdita, ByVal sVariable As Variant)
    
    Dim sVar As String, i As Integer
    
    
    If sTipo <= 0 Or sTipo > 4 Then Err.Raise 5
    If Trim(sCampo) = "" Then Err.Raise 5
    
    contador = contador + 1
    ReDim Preserve TVar(contador)
    
    If TypeName(sVariable) = "TextBox" Then
        sVar = "" & sVariable.Text
    ElseIf TypeName(sVariable) = "Label" Then
        sVar = "" & sVariable.Tag
    ElseIf TypeName(sVariable) = "DTPicker" Then
        sVar = "" & sVariable.Value
    ElseIf Not TypeName(sVariable) = "Object" Then
        sVar = "" & sVariable
    ElseIf TypeName(sVariable) = "Object" Then
        For i = 0 To sVariable.Count - 1
            If sVariable(i).Value = True Then
                sVar = i
            End If
        Next i
    End If
    
    TVar(contador).Conforme = True
    TVar(contador).ActualizarEn = sActualizaEn
    If sRequerido = True Then
        If Trim(sVar) = "" Then
            TVar(contador).Conforme = False
        End If
    End If
    
    TVar(contador).Campo = sCampo
    If sTipo = Caracter Then
        TVar(contador).Variable = "'" & ObjFunciones.ReemplazarCaracter(sVar) & "'"
    ElseIf sTipo = Numerico Then
        TVar(contador).Variable = CDbl(0 & Val(sVar))
    ElseIf sTipo = Fecha Then
        TVar(contador).Variable = "'" & Trim$(sVar) & "'"
    ElseIf sTipo = Dato Then
        TVar(contador).Variable = Trim$(sVar)
    End If
    
    
    
End Property

Public Property Let Criterio(ByVal sCriterio As String)
    If Trim(sCriterio) = "" Then Err.Raise 5
    varCriterio = Trim$(sCriterio)
End Property



Private Sub Class_Initialize()
    contador = -1
    varCriterio = ""
    varTabla = ""
    Cadena1 = ""
    Cadena2 = ""
    sSq = ""
    Erase TVar
    Set ObjFunciones = New ClsFunciones
    Set Rs = New ADODB.Recordset
End Sub

Private Sub Class_Terminate()
    contador = -1
    varCriterio = ""
    varTabla = ""
    Cadena1 = ""
    Cadena2 = ""
    sSq = ""
    Erase TVar
    Set ObjFunciones = Nothing
    Set Rs = Nothing
End Sub

