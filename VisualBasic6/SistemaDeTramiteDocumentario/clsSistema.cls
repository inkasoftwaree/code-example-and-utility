VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSistema"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'averigua direccion de IP

Private Const MAX_WSADescription = 256
Private Const MAX_WSASYSStatus = 128
Private Const ERROR_SUCCESS       As Long = 0
Private Const WS_VERSION_REQD     As Long = &H101
Private Const WS_VERSION_MAJOR    As Long = WS_VERSION_REQD \ &H100 And &HFF&
Private Const WS_VERSION_MINOR    As Long = WS_VERSION_REQD And &HFF&
Private Const MIN_SOCKETS_REQD    As Long = 1
Private Const SOCKET_ERROR        As Long = -1

Private Type HOSTENT
   hName      As Long
   hAliases   As Long
   hAddrType  As Integer
   hLen       As Integer
   hAddrList  As Long
End Type

Private Type WSAData
   wVersion      As Integer
   wHighVersion  As Integer
   szDescription(0 To MAX_WSADescription)   As Byte
   szSystemStatus(0 To MAX_WSASYSStatus)    As Byte
   wMaxSockets   As Integer
   wMaxUDPDG     As Integer
   dwVendorInfo  As Long
End Type

Private Declare Function WSAGetLastError Lib "wsock32.dll" () As Long
Private Declare Function WSAStartup Lib "wsock32.dll" (ByVal wVersionRequired As Long, lpWSADATA As WSAData) As Long
Private Declare Function WSACleanup Lib "wsock32.dll" () As Long
Private Declare Function gethostname Lib "wsock32.dll" (ByVal szHost As String, ByVal dwHostLen As Long) As Long
Private Declare Function gethostbyname Lib "wsock32.dll" (ByVal szHost As String) As Long
'FIXIT: As Any no se admite en Visual Basic .NET. Utilice un tipo específico.              FixIT90210ae-R5608-H1984
Private Declare Sub CopyMemory Lib "Kernel32" Alias "RtlMoveMemory" (hpvDest As Any, ByVal hpvSource As Long, ByVal cbCopy As Long)
'Fin de averigua direccion de IP
'**********************************Datos del Sistema******************************************************
Private Declare Sub GetSystemTime Lib "Kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare Sub GlobalMemoryStatus Lib "Kernel32" (lpbuffer As MEMORYSTATUS)
Private Declare Sub GetSystemInfo Lib "Kernel32" (lpSystemInfo As SYSTEM_INFO)
Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpbuffer As String, nSize As Long) As Long
Private Declare Function GetComputerName Lib "kernel32.dll" Alias "GetComputerNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Private Type SYSTEMTIME
        wAño As Integer
        wMes As Integer
        wDiaOfWeek As Integer
        wDia As Integer
        wHora As Integer
        wMinuto As Integer
        wSegundo As Integer
        wMilisegundo As Integer
End Type
Dim hTiempoSistema As SYSTEMTIME

Private Type MEMORYSTATUS
        dwLength As Long
        dwMemoryLoad As Long
        dwTotalPhys As Long
        dwAvailPhys As Long
        dwTotalPageFile As Long
        dwAvailPageFile As Long
        dwTotalVirtual As Long
        dwAvailVirtual As Long
End Type
Dim hMemoria As MEMORYSTATUS
Private Type SYSTEM_INFO
        dwOemID As Long
        dwPageSize As Long
        lpMinimumApplicationAddress As Long
        lpMaximumApplicationAddress As Long
        dwActiveProcessorMask As Long
        dwNumberOrfProcessors As Long
        dwProcessorType As Long
        dwAllocationGranularity As Long
        dwReserved As Long
End Type
Dim hSistema As SYSTEM_INFO

'***********************************************Fin de Datos del Sistema****************************

'*********************************Version del sistema operativo*************************************************
Private Declare Function GetVersionEx Lib "Kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long
Private Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformId As Long
    szCSDVersion As String * 128
End Type
'*****************************************Fin de Version del Sistema Operativo*********************

Public Function Sistema() As Collection
  Dim objFunciones As ClsFunciones
  Set objFunciones = New ClsFunciones
  
  Dim s As String, cnt&, dl&, varSistema As New Collection
  
  GetSystemTime hTiempoSistema
  varSistema.Add Item:=objFunciones.ReemplazarCaracter( _
                       "Hora:  " & hTiempoSistema.wHora & ":" & _
                            hTiempoSistema.wMinuto & ":" & _
                            hTiempoSistema.wSegundo & _
                            Chr(13) & Chr(10) & _
                       "Fecha: " & hTiempoSistema.wDia & "/" & _
                            hTiempoSistema.wMes & "/" & _
                            hTiempoSistema.wAño), _
                 Key:="Tiempo"
    
  GlobalMemoryStatus hMemoria
  varSistema.Add Item:=objFunciones.ReemplazarCaracter( _
                       "Total memroria virtual: " & hMemoria.dwTotalVirtual & Chr(13) & Chr(10) & _
                       "Total memoria física: " & hMemoria.dwTotalPhys & Chr(13) & Chr(10) & _
                       "Virtual disponible: " & hMemoria.dwAvailVirtual & Chr(13) & Chr(10) & _
                       "Física disponible: " & hMemoria.dwAvailPhys), _
                 Key:="Memoria"
        
  GetSystemInfo hSistema
  varSistema.Add Item:=objFunciones.ReemplazarCaracter( _
                       "Numero de Procesadores: " & hSistema.dwNumberOrfProcessors & Chr(13) & Chr(10) & _
                       "Tipo procesador: " & hSistema.dwProcessorType), _
                 Key:="Procesadores"
       
  cnt& = 199
  s = String$(200, 0)
  dl& = GetUserName(s, cnt)
  varSistema.Add Item:="" & objFunciones.ReemplazarCaracter(s), _
                 Key:="Usuario"
        
  cnt& = 199
  s = String$(200, 0)
  dl& = GetComputerName(s, cnt)
  varSistema.Add Item:=objFunciones.ReemplazarCaracter(Trim$(s)), _
                 Key:="Maquina"
                 
 '***Version de Windows
  
    Dim varSistemaOperativoInformacion As OSVERSIONINFO, PId As String, ret As Long
    'Set the structure size
    varSistemaOperativoInformacion.dwOSVersionInfoSize = Len(varSistemaOperativoInformacion)
    'Get the Windows version
    ret = GetVersionEx(varSistemaOperativoInformacion)
    'Chack for errors
    If ret& = 0 Then MsgBox "Error Getting Version Information": Exit Function
    'Print the information to the form
    Select Case varSistemaOperativoInformacion.dwPlatformId
        Case 0
            PId = "Windows 32s "
        Case 1
            PId = "Windows 95/98"
        Case 2
            PId = "Windows NT "
    End Select
    
    varSistema.Add Item:=PId, _
                   Key:="SistemaOperativo"
'FIXIT: Reemplazar la función 'Str' con la función 'Str$'.                                 FixIT90210ae-R9757-R1B8ZE
'FIXIT: Reemplazar la función 'LTrim' con la función 'LTrim$'.                             FixIT90210ae-R9757-R1B8ZE
    varSistema.Add Item:=objFunciones.ReemplazarCaracter(Str$(varSistemaOperativoInformacion.dwMajorVersion) + "." + LTrim(Str(varSistemaOperativoInformacion.dwMinorVersion))), _
                   Key:="VersionSistemaOperativo"
'FIXIT: Reemplazar la función 'Str' con la función 'Str$'.                                 FixIT90210ae-R9757-R1B8ZE
    varSistema.Add Item:=objFunciones.ReemplazarCaracter(Str(varSistemaOperativoInformacion.dwBuildNumber)), _
                   Key:="CompiladoSistemaOperativo"
    
  Set Sistema = varSistema
  Set objFunciones = Nothing
End Function
Public Function IP() As String

   Dim sHostName    As String * 256
   Dim lpHost    As Long
   Dim Host      As HOSTENT
   Dim dwIPAddr  As Long
   Dim tmpIPAddr() As Byte
   Dim i         As Integer
   Dim sIPAddr  As String
   
   If Not SocketsInitialize() Then
      IP = ""
      Exit Function
   End If
   If gethostname(sHostName, 256) = SOCKET_ERROR Then
      IP = ""
      MsgBox "Windows Sockets error " & Str$(WSAGetLastError()) & _
              " has occurred. Unable to successfully get Host Name."
      SocketsCleanup
      Exit Function
   End If
   sHostName = Trim$(sHostName)
   lpHost = gethostbyname(sHostName)
    
   If lpHost = 0 Then
      IP = ""
      MsgBox "Windows Sockets are not responding. " & _
              "Unable to successfully get Host Name."
      SocketsCleanup
      Exit Function
   End If
   CopyMemory Host, lpHost, Len(Host)
   CopyMemory dwIPAddr, Host.hAddrList, 4
'FIXIT: En Visual Basic .NET no se admiten matrices con límite inferior distinto de cero     FixIT90210ae-R9815-H1984
   ReDim tmpIPAddr(1 To Host.hLen)
   CopyMemory tmpIPAddr(1), dwIPAddr, Host.hLen
   For i = 1 To Host.hLen
      sIPAddr = sIPAddr & tmpIPAddr(i) & "."
   Next
   IP = Mid$(sIPAddr, 1, Len(sIPAddr) - 1)
   
   SocketsCleanup
    
End Function
Public Function HostName() As String

    Dim sHostName As String * 256
    
    If Not SocketsInitialize() Then
        HostName = ""
        Exit Function
    End If
    
    If gethostname(sHostName, 256) = SOCKET_ERROR Then
        HostName = ""
        MsgBox "Windows Sockets error " & Str$(WSAGetLastError()) & _
                " has occurred.  Unable to successfully get Host Name."
        SocketsCleanup
        Exit Function
    End If
    
    HostName = Left$(sHostName, InStr(sHostName, Chr(0)) - 1)
    SocketsCleanup

End Function
'FIXIT: Declare 'HiByte' con un tipo de datos de enlace en tiempo de compilación           FixIT90210ae-R1672-R1B8ZE
Private Function HiByte(ByVal wParam As Integer)

    HiByte = wParam \ &H100 And &HFF&
 
End Function
'FIXIT: Declare 'LoByte' con un tipo de datos de enlace en tiempo de compilación           FixIT90210ae-R1672-R1B8ZE
Private Function LoByte(ByVal wParam As Integer)

    LoByte = wParam And &HFF&

End Function
Private Sub SocketsCleanup()

    If WSACleanup() <> ERROR_SUCCESS Then
        MsgBox "Socket error occurred in Cleanup."
    End If
    
End Sub

Private Function SocketsInitialize() As Boolean

   Dim WSAD As WSAData
   Dim sLoByte As String
   Dim sHiByte As String
   
   If WSAStartup(WS_VERSION_REQD, WSAD) <> ERROR_SUCCESS Then
      MsgBox "The 32-bit Windows Socket is not responding."
      SocketsInitialize = False
      Exit Function
   End If
   
   
   If WSAD.wMaxSockets < MIN_SOCKETS_REQD Then
        MsgBox "This application requires a minimum of " & _
                CStr(MIN_SOCKETS_REQD) & " supported sockets."
        
        SocketsInitialize = False
        Exit Function
   End If
   
   
   If LoByte(WSAD.wVersion) < WS_VERSION_MAJOR Or _
     (LoByte(WSAD.wVersion) = WS_VERSION_MAJOR And _
      HiByte(WSAD.wVersion) < WS_VERSION_MINOR) Then
      
      sHiByte = CStr(HiByte(WSAD.wVersion))
      sLoByte = CStr(LoByte(WSAD.wVersion))
      
      MsgBox "Sockets version " & sLoByte & "." & sHiByte & _
             " is not supported by 32-bit Windows Sockets."
      
      SocketsInitialize = False
      Exit Function
      
   End If
    SocketsInitialize = True
End Function





