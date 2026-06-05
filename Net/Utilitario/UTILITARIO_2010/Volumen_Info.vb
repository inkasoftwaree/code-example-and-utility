Option Explicit On 
Option Strict On
Imports System
Imports System.Runtime.InteropServices
Imports System.IO
Imports System.Text
Imports System.Drawing

Public Enum VolumeTypes
    Unknown ' The drive type cannot be determined.
    Invalid ' The root path is invalid. For example, no volume is mounted at the path.
    Removable ' The disk can be removed from the drive.
    Fixed ' The disk cannot be removed from the drive.
    Remote ' The drive is a remote (network) drive.
    CDROM ' The drive is a CD-ROM drive.
    RAMDisk ' The drive is a RAM disk.
End Enum

''' <summary>
''' Represents the different supporting flags that may be set on a file system.
''' </summary>
<Flags()> _
Public Enum VolumeFlags
    Unknown = &H0
    CaseSensitive = &H1
    Compressed = &H8000
    PersistentACLS = &H8
    PreservesCase = &H2
    [ReadOnly] = &H80000
    SupportsEncryption = &H20000
    SupportsFileCompression = &H10
    SupportsNamedStreams = &H40000
    SupportsObjectIDs = &H10000
    SupportsQuotas = &H20
    SupportsReparsePoints = &H80
    SupportsSparseFiles = &H40
    SupportsUnicodeOnVolume = &H4
End Enum

''' <summary>
''' Presents information about a volume.
''' </summary>
Public Class Volumen_Info
    '        *********************************************************
    '		* Private Constants
    '		********************************************************
    Private Const NAMESIZE As Integer = 80
    Private Const MAX_PATH As Integer = 256
    Private Const FILE_ATTRIBUTE_NORMAL As Integer = 128
    Private Const SHGFI_USEFILEATTRIBUTES As Integer = 16
    Private Const SHGFI_ICON As Integer = 256
    Private Const SHGFI_LARGEICON As Integer = 0
    Private Const SHGFI_SMALLICON As Integer = 1

    '        *********************************************************
    '		* Private Structures
    '		********************************************************
    <StructLayout(LayoutKind.Sequential)> _
    Private Class UniversalNameInfo
        Public NetworkPath As String = Nothing
    End Class

    <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Ansi)> _
    Public Structure SHFILEINFOA
        Public hIcon As IntPtr
        Public iIcon As Integer
        Public dwAttributes As System.UInt32
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=MAX_PATH)> _
        Public szDisplayName As String
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=NAMESIZE)> _
        Public szTypeName As String
    End Structure

    <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Unicode)> _
    Public Structure SHFILEINFO
        Public hIcon As IntPtr
        Public iIcon As Integer
        Public dwAttributes As System.UInt32
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=MAX_PATH)> _
        Public szDisplayName As String
        <MarshalAs(UnmanagedType.ByValTStr, SizeConst:=NAMESIZE)> _
        Public szTypeName As String
    End Structure

    '        *********************************************************
    '		* Private Enums
    '		********************************************************
    Private Enum UniInfoLevels
        Universal = 1
        Remote = 2
    End Enum

    '        *********************************************************
    '		 * Method Imports
    '		 ********************************************************
    <DllImport("mpr.dll")> _
    Private Shared Function WNetGetUniversalName(ByVal driveLetter As String, ByVal InfoLevel As UniInfoLevels, ByVal Ptr As IntPtr, ByRef UniSize As UInt32) As UInt32
    End Function
    <DllImport("kernel32.dll")> _
    Private Shared Function GetDriveType(ByVal driveLetter As String) As Long
    End Function
    <DllImport("Shell32.dll")> _
    Private Shared Function SHGetFileInfo(ByVal pszPath As String, ByVal dwFileAttributes As System.UInt32, ByRef psfi As SHFILEINFO, ByVal cbFileInfo As System.UInt32, ByVal uFlags As System.UInt32) As IntPtr
    End Function
    <DllImport("kernel32.dll")> _
    Private Shared Function GetVolumeInformation(ByVal PathName As String, ByVal VolumeNameBuffer As StringBuilder, ByVal VolumeNameSize As UInt32, ByRef VolumeSerialNumber As UInt32, ByRef MaximumComponentLength As UInt32, ByRef FileSystemFlags As UInt32, ByVal FileSystemNameBuffer As StringBuilder, ByVal FileSystemNameSize As UInt32) As Long
    End Function

    '        *********************************************************
    '		 * Member Variables
    '		 ********************************************************
    Private uri_Renamed As Uri
    Private largeIcon_Renamed As Icon
    Private smallIcon_Renamed As Icon
    Private volLabel As String
    Private volType As VolumeTypes
    Private serNum As UInt32
    Private maxCompLen As UInt32
    Private volFlags As VolumeFlags
    Private fsName As String

    '        *********************************************************
    '		 * Constructors
    '		 ********************************************************
    Public Sub New(ByVal uri As Uri)
        ' Make sure we were passed something
        If uri Is Nothing Then
            Throw New ArgumentNullException
        End If

        ' Make sure we can handle this type of uri
        If (Not uri.IsFile) Then
            Throw New InvalidVolumeException(uri)
        End If

        ' Make sure Uri is trailed properly
        If (Not uri.LocalPath.EndsWith("\")) Then
            Throw New InvalidVolumeException(uri)
        End If

        ' Store the Uri
        Me.uri_Renamed = uri

        ' Build information. 
        Refresh()
    End Sub

    '        *********************************************************
    '		 * Utility Methods
    '		 ********************************************************
    Private Function FlagSet(ByVal Flag As VolumeFlags) As Boolean
        Return ((volFlags And Flag) = Flag)
    End Function

    '        *********************************************************
    '		 * Methods
    '		 ********************************************************
    Public Sub Refresh()
        ' Declare Receiving Variables
        Dim VolLabel As New StringBuilder(256) ' Label
        Dim VolFlags As New UInt32
        Dim FSName As New StringBuilder(256) ' File System Name
        ' Set defaults
        largeIcon_Renamed = Nothing
        smallIcon_Renamed = Nothing
        'volLabel = ""
        volType = VolumeTypes.Invalid
        serNum = System.Convert.ToUInt32(0)
        maxCompLen = System.Convert.ToUInt32(0)
        VolFlags = Convert.ToUInt32(VolumeFlags.Unknown)
        FSName = ""

        ' Get the volume type
        volType = CType(GetDriveType(uri_Renamed.LocalPath), VolumeTypes)

        ' If not successful, throw an exception
        If volType = VolumeTypes.Invalid Then
            Throw New InvalidVolumeException(uri_Renamed)
        End If



        ' Attempt to retreive the information
        Dim Ret As Long = GetVolumeInformation(uri_Renamed.LocalPath, VolLabel, System.Convert.ToUInt32(VolLabel.Capacity), serNum, maxCompLen, VolFlags, FSName, System.Convert.ToUInt32(FSName.Capacity))
        ' if (Ret != 0) throw new VolumeAccessException();

        ' Move to regular variables
        Me.volLabel = VolLabel.ToString()
        Me.volFlags = CType(System.Convert.ToInt32(VolFlags), VolumeFlags)
        Me.fsName = FSName.ToString()

        ' Attempt to get icons
        largeIcon_Renamed = GetIcon(True)
        smallIcon_Renamed = GetIcon(False)
    End Sub

    Private Function GetIcon(ByVal Large As Boolean) As Icon
        ' Holder
        Dim Ret As Icon = Nothing

        ' Attempt
        Try
            ' Create structure
            Dim shfi As New SHFILEINFO

            ' Calc Flags
            Dim flgs As Integer = SHGFI_USEFILEATTRIBUTES Or SHGFI_ICON
            If (Not Large) Then
                flgs = flgs Or SHGFI_SMALLICON
            End If

            ' Call method
            SHGetFileInfo(uri_Renamed.LocalPath, Convert.ToUInt32(FILE_ATTRIBUTE_NORMAL), shfi, System.Convert.ToUInt32(Marshal.SizeOf(shfi)), Convert.ToUInt32(flgs))

            ' Return the icon
            Ret = Icon.FromHandle(shfi.hIcon)
        Catch
        End Try

        ' Return icon.
        Return Ret
    End Function

    '        *********************************************************
    '		 * Properties
    '		 ********************************************************
    Public ReadOnly Property Uri() As Uri
        Get
            Return uri_Renamed
        End Get
    End Property

    Public ReadOnly Property VolumeType() As VolumeTypes
        Get
            Return volType
        End Get
    End Property

    Public ReadOnly Property UncPath() As String
        Get
            ' Make sure it's the right type
            If volType <> VolumeTypes.Remote Then
                Throw New InvalidVolumeTypeException
            End If

            ' If it is a Unc path, just return the root
            If uri_Renamed.IsUnc Then
                Return uri_Renamed.LocalPath
            End If

            ' It's a mapped drive letter, we have to perform the lookup
            ' Allocate Memory
            Dim Sze As System.UInt32 = System.Convert.ToUInt32(255)
            Dim Buff As IntPtr = Marshal.AllocCoTaskMem(System.Convert.ToInt32(Sze))

            ' Call API to perform lookup
            Dim Ret As Integer = Convert.ToInt32(WNetGetUniversalName(uri_Renamed.LocalPath, UniInfoLevels.Universal, Buff, Sze))

            If Ret <> 0 Then
                Marshal.FreeCoTaskMem(Buff)
                Throw New VolumeAccessException
            End If

            ' Get the result
            Dim Result As UniversalNameInfo = CType(Marshal.PtrToStructure(Buff, GetType(UniversalNameInfo)), UniversalNameInfo)

            ' Free the memory
            Marshal.FreeCoTaskMem(Buff)

            ' Get result
            Dim sRes As String = Result.NetworkPath
            If (Not sRes.EndsWith("\")) Then
                sRes &= "\"
            End If

            ' Return the result
            Return sRes
        End Get
    End Property

    Public ReadOnly Property LargeIcon() As Icon
        Get
            Return largeIcon_Renamed
        End Get
    End Property

    Public ReadOnly Property SmallIcon() As Icon
        Get
            Return smallIcon_Renamed
        End Get
    End Property

    Public ReadOnly Property Label() As String
        Get
            Return volLabel
        End Get
    End Property

    Public ReadOnly Property SerialNumber() As UInt32
        Get
            Return serNum
        End Get
    End Property

    Public ReadOnly Property MaxComponentLen() As UInt32
        Get
            Return maxCompLen
        End Get
    End Property

    Public ReadOnly Property Flags() As VolumeFlags
        Get
            Return volFlags
        End Get
    End Property

    Public ReadOnly Property CaseSensitive() As Boolean
        Get
            Return FlagSet(VolumeFlags.CaseSensitive)
        End Get
    End Property

    Public ReadOnly Property Compressed() As Boolean
        Get
            Return FlagSet(VolumeFlags.Compressed)
        End Get
    End Property

    Public ReadOnly Property PersistentACLS() As Boolean
        Get
            Return FlagSet(VolumeFlags.PersistentACLS)
        End Get
    End Property


    Public ReadOnly Property PreservesCase() As Boolean
        Get
            Return FlagSet(VolumeFlags.PreservesCase)
        End Get
    End Property

    Public ReadOnly Property [ReadOnly]() As Boolean
        Get
            Return FlagSet(VolumeFlags.ReadOnly)
        End Get
    End Property

    Public ReadOnly Property SupportsEncryption() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsEncryption)
        End Get
    End Property

    Public ReadOnly Property SupportsFileCompression() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsFileCompression)
        End Get
    End Property

    Public ReadOnly Property SupportsNamedStreams() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsNamedStreams)
        End Get
    End Property

    Public ReadOnly Property SupportsObjectIDs() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsObjectIDs)
        End Get
    End Property

    Public ReadOnly Property SupportsQuotas() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsQuotas)
        End Get
    End Property

    Public ReadOnly Property SupportsReparsePoints() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsReparsePoints)
        End Get
    End Property

    Public ReadOnly Property SupportsSparseFiles() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsSparseFiles)
        End Get
    End Property

    Public ReadOnly Property SupportsUnicodeOnVolume() As Boolean
        Get
            Return FlagSet(VolumeFlags.SupportsUnicodeOnVolume)
        End Get
    End Property


    '        *********************************************************
    '		 * Static Creators
    '		 ********************************************************
    Public ReadOnly Property CurrentVolume() As Volumen_Info
        Get
            Return New Volumen_Info(New Uri(Directory.GetDirectoryRoot(Directory.GetCurrentDirectory())))
        End Get
    End Property
End Class

