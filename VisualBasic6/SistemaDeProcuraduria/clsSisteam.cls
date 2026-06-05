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
'*************************************************Version del Sistema Operativo**********************
Private Const VER_PLATFORM_WIN32s = 0
Private Const VER_PLATFORM_WIN32_WINDOWS = 1
Private Const VER_PLATFORM_WIN32_NT = 2
Private Type INFORMACIONVERSIONWINDOWS
    OSVSize         As Long
    dwVerMajor      As Long
    dwVerMinor      As Long
    dwBuildNumber   As Long
    IdentificadorPlataforma      As Long
    szCSDVersion    As String * 128
End Type
Private Type OTRAS_INFORMACIONES_WINDOWS
    IdentificadorPlataforma      As Long
    Nombre_Version     As String
    Numero_Version      As String
    ServicePack     As String
    Numero_BUILD         As String
End Type
Private WM As OTRAS_INFORMACIONES_WINDOWS
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As INFORMACIONVERSIONWINDOWS) As Long
'*****************************************IP***********************************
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
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, ByVal hpvSource As Long, ByVal cbCopy As Long)
'*******************************************Fin IP
'**********************************Datos del Sistema******************************************************
Private Declare Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Private Declare Sub GlobalMemoryStatus Lib "kernel32" (lpbuffer As MEMORYSTATUS)
Private Declare Sub GetSystemInfo Lib "kernel32" (lpSystemInfo As SYSTEM_INFO)
Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpbuffer As String, nSize As Long) As Long
Private Declare Function GetComputerName Lib "kernel32.dll" Alias "GetComputerNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long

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
Public Function GetWinVersion() As Collection
    Dim objSistema As New Collection
    Dim objFunciones As New ClsFunciones
    Set objFunciones = New ClsFunciones
    #If Win32 Then
        Dim OSV As INFORMACIONVERSIONWINDOWS
        Dim pos As Integer
        Dim sVer As String
        Dim sBuild As String
        OSV.OSVSize = Len(OSV)
        If GetVersionEx(OSV) = 1 Then
            'IdentificadorPlataforma contiene el valor representativo del S.O
            objSistema.Add Item:=objFunciones.ReemplazarCaracter(Trim$(OSV.IdentificadorPlataforma)), _
            Key:="IdentificadorPlataforma"
            'WIN.IdentificadorPlataforma = OSV.IdentificadorPlataforma
            Select Case OSV.IdentificadorPlataforma
            Case VER_PLATFORM_WIN32s:
                objSistema.Add Item:="Win32s", Key:="Version"
                'WIN.Nombre_Version = "Win32s"
            Case VER_PLATFORM_WIN32_NT:
                objSistema.Add Item:="Windows NT", Key:="Version"
                'WIN.Nombre_Version = "Windows NT"
                Select Case OSV.dwVerMajor
                Case 4:
                    objSistema.Add Item:="Windows NT", Key:="Version"
                    'WIN.Nombre_Version = "Windows NT"
                Case 5:
                    Select Case OSV.dwVerMinor
                    Case 0:
                        objSistema.Add Item:="Windows 2000", Key:="Version"
                        'WIN.Nombre_Version = "Windows 2000"
                    Case 1:
                        objSistema.Add Item:="Windows XP", Key:="Version"
                        'WIN.Nombre_Version = "Windows XP"
                    End Select
                End Select
                
            Case VER_PLATFORM_WIN32_WINDOWS:
                'Para 95 o 98.
                Select Case OSV.dwVerMinor
                Case 0:
                    objSistema.Add Item:="Windows 95", Key:="Version"
                    'WIN.Nombre_Version = "Windows 95"
                Case 90:
                    objSistema.Add Item:="Windows ME", Key:="Version"
                    'WIN.Nombre_Version = "Windows ME"
                Case Else:
                    objSistema.Add Item:="Windows 98", Key:="Version"
                    'WIN.Nombre_Version = "Windows 98"
                End Select
            End Select
            'Numero de la version
            objSistema.Add Item:=OSV.dwVerMajor & "." & OSV.dwVerMinor, Key:="NumeroVersion"
            'WIN.Numero_Version = OSV.dwVerMajor & "." & OSV.dwVerMinor
            'El build
            objSistema.Add Item:=(OSV.dwBuildNumber And &HFFFF&), Key:="NumeroVersion"
            'WIN.Numero_BUILD = (OSV.dwBuildNumber And &HFFFF&)
            pos = InStr(OSV.szCSDVersion, Chr$(0))
            If pos Then
                objSistema.Add Item:=Left$(OSV.szCSDVersion, pos - 1), Key:="NumeroVersion"
                'WIN.ServicePack = Left$(OSV.szCSDVersion, pos - 1)
            End If
        End If
    #Else
        'Si llegamos aqui, es que es un Windows 3.X, o sea, no es plataforma de 32 Bits
        objSistema.Add Item:="Windows 3.x", Key:="Version"
        'WIN.Nombre_Version = "Windows 3.x"
        #End If
        Set objFunciones = Nothing
    End Function
    
    
    Public Function EsWindows_95() As Boolean
        #If Win32 Then
            Dim OSV As INFORMACIONVERSIONWINDOWS
            OSV.OSVSize = Len(OSV)
            If GetVersionEx(OSV) = 1 Then
                EsWindows_95 = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_WINDOWS) And (OSV.dwVerMajor = 4 And OSV.dwVerMinor = 0)
            End If
            #End If
        End Function
        
        
        Public Function EsWindows_98() As Boolean
            #If Win32 Then
                Dim OSV As INFORMACIONVERSIONWINDOWS
                OSV.OSVSize = Len(OSV)
                If GetVersionEx(OSV) = 1 Then
                    EsWindows_98 = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_WINDOWS) And (OSV.dwVerMajor > 4) Or (OSV.dwVerMajor = 4 And OSV.dwVerMinor > 0)
                End If
                #End If
            End Function
            
            Public Function EsWindows_ME() As Boolean
                #If Win32 Then
                    Dim OSV As INFORMACIONVERSIONWINDOWS
                    OSV.OSVSize = Len(OSV)
                    If GetVersionEx(OSV) = 1 Then
                        EsWindows_ME = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_WINDOWS) And (OSV.dwVerMajor = 4 And OSV.dwVerMinor = 90)
                    End If
                    #End If
                End Function
                
                Public Function EsWindows_NT4() As Boolean
                    #If Win32 Then
                        Dim OSV As INFORMACIONVERSIONWINDOWS
                        OSV.OSVSize = Len(OSV)
                        If GetVersionEx(OSV) = 1 Then
                            EsWindows_NT4 = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_NT) And (OSV.dwVerMajor = 4)
                        End If
                        #End If
                    End Function
                    
                    Public Function EsWindows_2000() As Boolean
                        #If Win32 Then
                            Dim OSV As INFORMACIONVERSIONWINDOWS
                            OSV.OSVSize = Len(OSV)
                            If GetVersionEx(OSV) = 1 Then
                                EsWindows_2000 = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_NT) And (OSV.dwVerMajor = 5 And OSV.dwVerMinor = 0)
                            End If
                            #End If
                        End Function
                        
                        Public Function EsWindows_XP() As Boolean
                            #If Win32 Then
                                Dim OSV As INFORMACIONVERSIONWINDOWS
                                OSV.OSVSize = Len(OSV)
                                If GetVersionEx(OSV) = 1 Then
                                    EsWindows_XP = (OSV.IdentificadorPlataforma = VER_PLATFORM_WIN32_NT) And (OSV.dwVerMajor = 5 And OSV.dwVerMinor = 1)
                                End If
                                #End If
                            End Function
                            
                            
                            Public Function GetWinVer() As String ' Version del sistema operativo
                                #If Win32 Then
                                    Dim OSV As INFORMACIONVERSIONWINDOWS
                                    Dim r As Long
                                    Dim pos As Integer
                                    Dim sVer As String
                                    Dim sBuild As String
                                    OSV.OSVSize = Len(OSV)
                                    If GetVersionEx(OSV) = 1 Then
                                        'IdentificadorPlataforma contiene un valor representativo de cada Windows
                                        Select Case OSV.IdentificadorPlataforma
                                        Case VER_PLATFORM_WIN32s:
                                            GetWinVer = "32s"
                                        Case VER_PLATFORM_WIN32_NT:
                                            Select Case OSV.dwVerMajor
                                            Case 3:
                                                Select Case OSV.dwVerMinor
                                                Case 0:  GetWinVer = "NT3"
                                                Case 1:  GetWinVer = "NT3.1"
                                                Case 5:  GetWinVer = "NT3.5"
                                                Case 51: GetWinVer = "NT3.51"
                                                End Select
                                                
                                            Case 4: GetWinVer = "NT 4"
                                            Case 5:
                                                
                                                Select Case OSV.dwVerMinor
                                                Case 0:  GetWinVer = "Win2000"
                                                Case 1:  GetWinVer = "WinXP"
                                                End Select
                                                
                                            End Select
                                            
                                        Case VER_PLATFORM_WIN32_WINDOWS:
                                            
                                            'Para win 95 or 98 o ME.
                                            Select Case OSV.dwVerMinor
                                            Case 0:    GetWinVer = "95"
                                            Case 90:   GetWinVer = "ME"
                                            Case Else: GetWinVer = "98"
                                            End Select
                                            
                                        End Select
                                        
                                    End If
                                    
                                #Else
                                    
                                    'Si llegamos aqui, es que estamos en una version Windows 3.11
                                    GetWinVer = "3x"
                                    #End If
                                End Function
                                
                                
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
                 
  Set Sistema = varSistema
  Set objFunciones = Nothing
End Function
Public Function IP() As String

   Dim sHostName    As String * 256
   Dim lpHost    As Long
   Dim Host      As HOSTENT
   Dim dwIPAddr  As Long
   Dim tmpIPAddr() As Byte
   Dim I         As Integer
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
   For I = 1 To Host.hLen
      sIPAddr = sIPAddr & tmpIPAddr(I) & "."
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

Public Function TipoUnidad(ByVal strLetra As String) As String
    strLetra = Left$(Trim$(strLetra), 1)
    Select Case GetDriveType(strLetra & ":\")   '"C:\"
    Case 2
        TipoUnidad = "DISCO REMOBIBLE"
    Case 3
        TipoUnidad = "DISCO DURO"
    Case Is = 4
        TipoUnidad = "REMOTO"
    Case Is = 5
        TipoUnidad = "CD-ROM"
    Case Is = 6
        TipoUnidad = "DISCO RAM"
    Case Else
        TipoUnidad = "NO RECONOCIDO"
    End Select
    
End Function

Public Function VolumenUnidad(ByVal strLetra As String) As String
    strLetra = Left$(Trim$(strLetra), 1)
    Dim Serial As Long, VName As String, FSName As String
    'Create buffers
    VName = String$(255, Chr$(0))
    FSName = String$(255, Chr$(0))
    'Get the volume information
    GetVolumeInformation strLetra & ":\", VName, 255, Serial, 0, 0, FSName, 255
    'Strip the extra chr$(0)'s
    VName = Left$(VName, InStr(1, VName, Chr$(0)) - 1)
    FSName = Left$(FSName, InStr(1, FSName, Chr$(0)) - 1)
    
    VolumenUnidad = Trim$(Hex$(Serial))
    
    'MsgBox "The Volume name of C:\ is '" + VName + "', the File system name of C:\ is '" + FSName + "' and the serial number of C:\ is '" + Trim(Str$(Serial)) + "'", vbInformation + vbOKOnly, App.Title
    
End Function




