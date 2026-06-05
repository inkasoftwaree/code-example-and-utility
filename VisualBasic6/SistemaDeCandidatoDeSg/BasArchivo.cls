VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClsArchivo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'=================================================================
' CLASS : CGetFilesFromPath
' AUTHOR : Harvey T.
' UPDATE : 06-03-02
' DESCRIPTION : -
'=================================================================
Option Explicit
Option Compare Text
Private Const sBSLASH As String = "\"
Private Const sDOT As String = "."
Public Event ComienzoExploracion()
Public Event ArchivoEncontrado(ByVal NombreArchivo As String)
Public Event CarpetaEncontrada(NombreCarpeta As String, Vista As String)
Public Event FinalExploracion()

Public Sub GetFilesFromPath(ByVal StartFolder As String, _
Optional ByVal IncludeSubFolders As Boolean = True, Optional ByVal FilterFileType As String = "")

    On Error GoTo ErrHandler
    
    RaiseEvent ComienzoExploracion
    
    '//some debug
    If Len(FilterFileType) Then
       If Not Left(FilterFileType, 1) = sDOT Then
          FilterFileType = sDOT & FilterFileType
       End If
    End If
    If Not Right(StartFolder, 1) = sBSLASH Then
       StartFolder = StartFolder & sBSLASH
    End If
    
    '//call main
    Call GetFilesListLocal(StartFolder, IncludeSubFolders, FilterFileType)
    
    RaiseEvent FinalExploracion
    Exit Sub
    
ErrHandler:

    MsgBox "ERROR" & vbCrLf & vbCrLf & Err.Description, vbInformation, TypeName(Me)

    
End Sub

Private Sub GetFilesListLocal(StartFolder As String, Optional IncludeSubFolders As Boolean = True, _
Optional FilterFileType As String = "", Optional IncludeStartFolder As Boolean = True)

   Dim FSO, Folder, SubFolder, SubFolders, Files, File
   Dim sFile As String

   Set FSO = CreateObject("Scripting.FileSystemObject")
   Set Folder = FSO.GetFolder(StartFolder)

   If IncludeStartFolder Then
      Set Files = Folder.Files
      For Each File In Files
          If Len(FilterFileType) Then
             If FileType(File.Name, FilterFileType) Then
                sFile = StartFolder & File.Name
                RaiseEvent ArchivoEncontrado(sFile)
             End If
            Else
             sFile = StartFolder & File.Name
             RaiseEvent ArchivoEncontrado(File)
          End If
      Next
   End If

   If IncludeSubFolders Then
      Set SubFolders = Folder.SubFolders
      For Each SubFolder In SubFolders
          RaiseEvent CarpetaEncontrada(StartFolder & SubFolder.Name & sBSLASH, SubFolder.Name)
           Set Files = SubFolder.Files
              For Each File In Files
                  If Len(FilterFileType) Then
                     If FileType(File.Name, FilterFileType) Then
                        sFile = StartFolder & SubFolder.Name & sBSLASH & File.Name
                        RaiseEvent ArchivoEncontrado(sFile)
                     End If
                    Else
                     'sFile = StartFolder & SubFolder.Name & sBSLASH & File.Name
                     'RaiseEvent ArchivoEncontrado(sFile)
                  End If
              Next
          Call GetFilesListLocal(StartFolder & SubFolder.Name & sBSLASH, , FilterFileType, False)
        Next
    End If
    
End Sub

Private Function FileType(FileName As String, s As String) As Boolean
  If Len(FileName) > Len(s) Then
     FileType = (Right(FileName, Len(s)) = s)
    Else
     FileType = False
  End If
End Function

