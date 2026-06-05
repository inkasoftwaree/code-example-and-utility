VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsSeguridadHHH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Enum EAdob
    Consulta = 1
    Actualizacion = 2
End Enum
Private varSql As String
Private objFunciones As ClsFunciones
Public Function Usuario(varUsuario As String, varClave As String, _
    Optional varCambioClave As Boolean = False, _
    Optional varClaveNueva As String, _
    Optional varClaveNuevaConfirma As String) As Boolean
    
    Dim ObjConexiones As New ClsConexion, varResultado As Integer
    If varCambioClave = False Then
        If Ingreso(varUsuario, varClave) = True Then
            Call DatoComputador
            varResultado = ObjConexiones.Actualizacion( _
            objFunciones.Parametros( _
            "UPDATE Personal SET fechaultimoacceso = GETDATE(), " & _
            "numerologeada = numerologeada + 1 " & _
            "WHERE codigo = '?' ", Glo.IDPersonal _
            ) _
            )
            
            Usuario = True
        Else
            MsgBox ("Clave y/o Usuario equivocados ó su usuario ha caducado")
        End If
        '****************Cambia Clave*****************************
        
    ElseIf varCambioClave = True Then
        If varClaveNueva <> "" And (varClaveNuevaConfirma = varClaveNueva) Then
            If Ingreso(varUsuario, varClave) = True Then
                varResultado = ObjConexiones.Actualizacion( _
                objFunciones.Parametros( _
                "UPDATE Personal SET clave = '?' WHERE codigo = '?' ", _
                objFunciones.Encripta(varClaveNueva), Glo.IDPersonal _
                ) _
                )
                Usuario = True
                MsgBox ("Su Clave fue cambiada con exito")
            Else
                MsgBox ("Clave o Usuario equivocados")
            End If
        Else
            MsgBox ("Las Claves nuevas deben ser iguales o no deben estar en blanco")
            Exit Function
        End If
    End If
End Function

Function Ingreso(varUsuario As String, varClave As String) As Boolean
    
    Dim ObjConexiones As New ClsConexion, Rs As New ADODB.Recordset
    varSql = "SELECT clave, fechaexpiracion, GETDATE() As fechaactual, activo, codigo, nombre, apellidop, apellidom, " & _
    "psistema, pedita, pelimina, pgraba, pcambio, pmensaje, " & _
    "preporte, pexcel, pword, pseleccion, pexpediente FROM Personal " & _
    "WHERE usuario = '" & varUsuario & "'"
    Set Rs = ObjConexiones.Consulta(varSql)
    If Rs.RecordCount <> 0 Then
        If objFunciones.Desencripta(Rs!clave) <> varClave Then
            Ingreso = False
            Exit Function
        End If
        If Not IsNull(Rs!fechaexpiracion) Then
            If Rs!fechaexpiracion < Rs!fechaactual Then
                Ingreso = False
                Exit Function
            End If
        End If
        If Not IsNull(Rs!Activo) Then
            If Rs!Activo = False Then
                Ingreso = False
                Exit Function
            End If
        End If
        
        Glo.IDPersonal = "" & Rs!Codigo
        Glo.Personal = "" & Rs!Nombre & " " & Rs!APELLIDOP & " " & Rs!APELLIDOM
        
        If Not IsNull(Rs!psistema) Then Glo.PRIVILEGIOMENUSISTEMA = Rs!psistema
        If Not IsNull(Rs!PEdita) Then Glo.PRIVILEGIOEDITA = Rs!PEdita
        If Not IsNull(Rs!PElimina) Then Glo.PRIVILEGIOELIMINA = Rs!PElimina
        If Not IsNull(Rs!PGraba) Then Glo.PRIVILEGIOGRABA = Rs!PGraba
        If Not IsNull(Rs!pcambio) Then Glo.PRIVILEGIOCAMBIO = Rs!pcambio
        If Not IsNull(Rs!PMensaje) Then Glo.PRIVILEGIOMENSAJE = Rs!PMensaje
        
        If Not IsNull(Rs!preporte) Then Glo.PRIVILEGIOReporte = Rs!preporte
        If Not IsNull(Rs!pexcel) Then Glo.PRIVILEGIOExcel = Rs!pexcel
        If Not IsNull(Rs!pword) Then Glo.PRIVILEGIOWord = Rs!pword
        If Not IsNull(Rs!pseleccion) Then Glo.PrivilegioSeleccion = Rs!pseleccion
        
        If Not IsNull(Rs!pexpediente) Then Glo.PrivilegioTribunalConstitucional = Rs!pexpediente
        
        '      FrmExpediente.MnuArchivo.Visible = Glo.PRIVILEGIOMENUSISTEMA
        '      FrmExpediente.Barra.Buttons("edita").Visible = Glo.PRIVILEGIOEDITA
        '      FrmExpediente.Barra.Buttons("cancela").Visible = Glo.PRIVILEGIOEDITA
        '      FrmExpediente.Barra.Buttons("elimina").Visible = Glo.PRIVILEGIOELIMINA
        '      FrmExpediente.Barra.Buttons("graba").Visible = Glo.PRIVILEGIOGRABA
        'FrmExpediente.Barra.Buttons("correo").Visible = Glo.PRIVILEGIOMENSAJE
        'FrmExpediente.MnuEliminados.Visible = Glo.PRIVILEGIOCAMBIO
        'FrmExpediente.MnuRaya1.Visible = Glo.PRIVILEGIOCAMBIO
        Ingreso = True
    End If
End Function

Private Sub DatoComputador()
    Dim Sistema As Collection, Rs As ADODB.Recordset, ObjConexiones As New ClsConexion, varResultado As Integer
    Set Sistema = objFunciones.Sistema
    
    Glo.Maquina = Sistema("Maquina")
    Glo.Usuario = Sistema("Usuario")
    
    Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Maquina WHERE nombre = '" & Glo.Maquina & "'")
    If Rs.RecordCount <> 0 Then
        Glo.IDMaquina = 0 & Rs!Codigo
    Else
        varResultado = ObjConexiones.Actualizacion("INSERT INTO Maquina (nombre) VALUES ('" & Glo.Maquina & "')")
        Set Rs = ObjConexiones.Consulta("SELECT SCOPE_IDENTITY() AS CODIGO")
        If Rs.RecordCount <> 0 Then
            Glo.IDMaquina = 0 & Rs!Codigo
        End If
    End If
    
    Set Rs = ObjConexiones.Consulta("SELECT codigo FROM Usuario WHERE nombre = '" & Glo.Usuario & "'")
    If Rs.RecordCount <> 0 Then
        Glo.IDUsuario = 0 & Rs!Codigo
    Else
        varResultado = ObjConexiones.Actualizacion("INSERT INTO Usuario (nombre) VALUES ('" & Glo.Maquina & "')")
        Set Rs = ObjConexiones.Consulta("SELECT SCOPE_IDENTITY() AS CODIGO")
        If Rs.RecordCount <> 0 Then
            Glo.IDUsuario = 0 & Rs!Codigo
        End If
    End If
End Sub

Private Sub Class_Initialize()
    Set objFunciones = New ClsFunciones
    
End Sub

Private Sub Class_Terminate()
    Set objFunciones = Nothing
End Sub
