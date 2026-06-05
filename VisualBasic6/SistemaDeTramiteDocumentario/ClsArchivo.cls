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
   GRABA
   EDITAR
End Enum

Private Enum EConsulta
   Actualiza = 0
   ConsultaRapida
End Enum

Public Enum ETipoDato
   Caracter = 1
   Numerico
   FECHA
   Dato
End Enum

Private sSq As String
Private contador As Integer
Private Cadena1 As String
Private Cadena2 As String
Private varAccion As Byte
Private varTabla As String
Private varCriterio As String
Private varCodigo As Double

Private varConexion As ADODB.Connection
Private Comando As New ADODB.Command
Private Conexion As New ADODB.Connection
Private Recordset As New ADODB.Recordset

'Para activar este evento, use RaiseEvent con la siguiente sintaxis:
'RaiseEvent fsdf[(arg1, arg2, ... , argn)]
Public Function Ejecuta() As Double 'ByRef Cnn As ADODB.Connection)
    Ejecuta = False
    If contador = -1 Then Exit Function
    Cadena1 = ""
    Cadena2 = ""
    For I = LBound(TVar) To UBound(TVar)
        If TVar(I).Conforme = False Then
           MsgBox ("Por favor ingrese el valor de " & TVar(I).Campo)
           GoTo 10:
        End If
        If varAccion = 1 Then
           If TVar(I).ActualizarEn = GrabaEdita Or TVar(I).ActualizarEn = GRABA Then
              Cadena1 = Cadena1 & TVar(I).Campo & ","
              Cadena2 = Cadena2 & TVar(I).Variable & ","
           End If
          ElseIf varAccion = 2 Then
           If TVar(I).ActualizarEn = GrabaEdita Or TVar(I).ActualizarEn = EDITAR Then
              Cadena1 = Cadena1 & TVar(I).Campo & " = " & TVar(I).Variable & ","
           End If
        End If
    Next I
    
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
          
          
  
          
  PConsulta Actualiza, sSq
  
  Ejecuta = 0
  Espera (0.5)
  PConsulta ConsultaRapida, "SELECT SCOPE_IDENTITY() AS CODIGO"
  If Recordset.RecordCount <> 0 Then
     varCodigo = 0 & Recordset!CODIGO
     Ejecuta = 0 & Recordset!CODIGO
  End If
    
  
10:
           
End Function

Public Property Let Accion(ByVal sTabla As String, _
       ByVal sConexion As Connection, _
       ByVal sAccion As EAccion)

  If sAccion < 0 Or sAccion > 2 Then Err.Raise 5
  varTabla = sTabla
  varAccion = sAccion
  Set varConexion = sConexion
   
  Set Comando.ActiveConnection = varConexion
  Comando.CommandType = adCmdText
                                   
  Recordset.CursorLocation = adUseClient
  Recordset.CursorType = adOpenKeyset
  Recordset.LockType = adLockPessimistic
  Recordset.ActiveConnection = varConexion
  
  
   
End Property

Public Property Let Variable(Optional ByVal sTipo As ETipoDato = Caracter, _
Optional ByVal sCampo As String, Optional sRequerido As Boolean = False, _
Optional sActualizaEn As EAccion = GrabaEdita, ByVal sVariable As Variant)

Dim sVar As String


    If sTipo <= 0 Or sTipo > 4 Then Err.Raise 5
    If Trim(sCampo) = "" Then Err.Raise 5
    
    contador = contador + 1
    ReDim Preserve TVar(contador)

    If TypeName(sVariable) = "TextBox" Then
       sVar = "" & sVariable.Text
      ElseIf TypeName(sVariable) = "Label" Then
       sVar = "" & sVariable.Caption
      ElseIf TypeName(sVariable) = "DTPicker" Then
       sVar = "" & sVariable.Value
      ElseIf Not TypeName(sVariable) = "Object" Then
       sVar = "" & sVariable
      ElseIf TypeName(sVariable) = "Object" Then
       For I = 0 To sVariable.Count - 1
           If sVariable(I).Value = True Then
              sVar = I
           End If
       Next I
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
       TVar(contador).Variable = "'" & FCaracter(sVar) & "'"
      ElseIf sTipo = Numerico Then
       TVar(contador).Variable = CDbl(0 & Val(sVar))
      ElseIf sTipo = FECHA Then
       TVar(contador).Variable = "'" & Trim$(sVar) & "'"
      ElseIf sTipo = Dato Then
       TVar(contador).Variable = Trim$(sVar)
    End If
    
    
    
End Property

Public Property Let Criterio(ByVal sCriterio As String)
   If Trim(sCriterio) = "" Then Err.Raise 5
   varCriterio = Trim$(sCriterio)
End Property

Private Function FCaracter(sValor As String) As String
    sValor = Replace(sValor, "'", "´", , -1)
    sValor = Replace(sValor, "?", "¿", , -1)
    sValor = Replace(sValor, Chr(0), Chr(32))
    FCaracter = UCase(Trim$(sValor))
End Function

Private Sub Class_Initialize()
  contador = -1
  varCriterio = ""
  varTabla = ""
  Cadena1 = ""
  Cadena2 = ""
  sSq = ""
  Erase TVar
End Sub

Private Sub Class_Terminate()
  contador = -1
  varCriterio = ""
  varTabla = ""
  Cadena1 = ""
  Cadena2 = ""
  sSq = ""
  Erase TVar
  Set Comando = Nothing
  Set varConexion = Nothing
  Set Recordset = Nothing
  
End Sub


Public Property Let InsertarImagen(ByVal sCampo As String, ByVal sObjeto As Image)

  Dim lnNumero
  Dim fl As Long, I As Long
  Dim Fragment As Long
  Dim Chunks
  Dim varChunk() As Byte
  If sObjeto.Picture = 0 Then
     If varAccion = 1 Then
        sSq = "UPDATE " & varTabla & " SET " & sCampo & " = NULL WHERE codigo = " & varCodigo
       ElseIf varAccion = 2 Then
        sSq = "UPDATE " & varTabla & " SET " & sCampo & " = NULL WHERE " & varCriterio
     End If
     PConsulta Actualiza, sSq
     GoTo 10
  End If

  If varAccion = 1 Then
     sSq = "SELECT " & sCampo & " FROM " & varTabla & " WHERE Codigo = " & varCodigo
    ElseIf varAccion = 2 Then
     sSq = "SELECT " & sCampo & " FROM " & varTabla & " WHERE " & varCriterio
  End If

  PConsulta ConsultaRapida, sSq

  If Recordset.EOF Then
     MsgBox ("No existe el registro")
     GoTo 10
  End If
     
  SavePicture sObjeto.Picture, "pictemp"
  lnNumero = FreeFile
  Open "pictemp" For Binary Access Read As lnNumero

'El fichero hay que partirlo en trozos....
      fl = LOF(lnNumero)    ' Longitud de los datos en el archivo
      If fl = 0 Then Close lnNumero: Exit Property
      Chunks = fl \ 16384
      Fragment = fl Mod 16384
'limpiamos el campo por si acaso...
      Recordset(0).AppendChunk Null
      ReDim varChunk(Fragment)
'Tomo un trozo del tamaño necesario
      Get lnNumero, , varChunk()
      Recordset(0).AppendChunk varChunk()
      ReDim varChunk(16384)
'y ahora los trozos que quedan todos igualitos ...
      For I = 1 To Chunks
        Get lnNumero, , varChunk()
        Recordset(0).AppendChunk varChunk()
      Next I
      Close lnNumero
'Cerramos el fichero, actualizamos y listo.....
      Recordset.Update
      Recordset.Close
10:

End Property


Private Sub PConsulta(sAccion As EConsulta, sConsulta As String)

  If sAccion = ConsultaRapida Then
    If Recordset.State = adStateOpen Then Recordset.Close
    Recordset.Source = sConsulta
    Recordset.Open
   ElseIf sAccion = Actualiza Then
    Comando.CommandText = sConsulta
    Comando.Execute
    'Cmd.CommandText = "COMMIT" 'Actualizacion del Registro
    'Cmd.Execute
  End If
  
End Sub


