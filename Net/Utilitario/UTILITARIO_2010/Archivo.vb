Option Explicit On 
Option Strict On
Imports System
Imports System.IO
Imports System.Collections

'	public class BE_Archivo_Info
'	{
'		private string tx_nombre_;
'		private string tx_ruta_;
'		private int nu_peso_;
'		public BE_Archivo_Info()
'		{	
'		}
'		public string tx_nombre
'		{
'			set {	tx_nombre_=value;}  
'			get { return tx_nombre_;}
'		}
'		public string tx_ruta
'		{
'			set {	tx_ruta_=value;}  
'			get { return tx_ruta_;}
'		}
'		public int nu_peso
'		{
'			set {	nu_peso_=value;}  
'			get { return nu_peso_;}
'		}
'
'	}



Public Class Archivo
    Public Delegate Sub Comienzo_Exploracion()
    Public Delegate Sub Archivo_Encontrado(ByVal file As FileInfo)
    Public Delegate Sub Carpeta_Encontrada(ByVal tx_carpeta As String, ByVal vista As String)
    Public Delegate Sub Final_Exploracion()

    Public Event eComienzoExploracion As Comienzo_Exploracion
    Public Event eArchivoEncontrado As Archivo_Encontrado
    Public Event eCarpetaEncontrada As Carpeta_Encontrada
    Public Event eFinalExploracion As Final_Exploracion

    Private Const sBSLASH As String = "\"
    Private Const sDOT As String = "."

    Public Sub New()
    End Sub


    Public Sub pListar(ByVal StartFolder As String, ByVal includeSubFolders As Boolean, ByVal FilterFileType As String)
        RaiseEvent eComienzoExploracion()
        If FilterFileType.Length > 0 Then
            If Not (FilterFileType.Substring(0, 1) = sDOT) Then
                FilterFileType = sDOT & FilterFileType
            End If
        End If

        If Not (StartFolder.Substring(StartFolder.Length - 1, 1) = sBSLASH) Then
            StartFolder = StartFolder & sBSLASH
        End If

        p_lst_Archivos(StartFolder, includeSubFolders, FilterFileType, True)

        RaiseEvent eFinalExploracion()
    End Sub

    Private Sub p_lst_Archivos(ByVal StartFolder As String, ByVal IncludeSubFolders As Boolean, ByVal FilterFileType As String, ByVal IncludeStartFolder As Boolean)
        Dim directoryinfo As New directoryinfo(StartFolder)
        Try
            If IncludeStartFolder = True Then
                For Each fsi As FileSystemInfo In directoryinfo.GetFileSystemInfos()
                    Dim file As New FileInfo(fsi.FullName)
                    If (Not Convert.ToBoolean((fsi.Attributes And FileAttributes.Directory))) Then
                        If FilterFileType.Length > 0 Then
                            If f_Tipo_Filtro(file, FilterFileType) = True Then
                                RaiseEvent eArchivoEncontrado(file)
                                'e_Archivo_Encontrado(fsi.FullName, fsi.Name.ToString() , file.Length );
                            End If
                        Else
                            RaiseEvent eArchivoEncontrado(file)
                            'e_Archivo_Encontrado(fsi.FullName , fsi.Name.ToString(), file.Length);
                        End If
                    Else
                        RaiseEvent eCarpetaEncontrada(fsi.FullName, fsi.Name.ToString())
                    End If
                    file = Nothing
                Next fsi
            End If

            If IncludeSubFolders = True Then
                'in = new  
                For Each o_dir As directoryinfo In directoryinfo.GetDirectories()
                    RaiseEvent eCarpetaEncontrada(StartFolder & o_dir.Name & sBSLASH, o_dir.Name)
                    For Each o_fil As FileSystemInfo In o_dir.GetFiles()
                        Dim file As New FileInfo(o_fil.FullName)
                        If FilterFileType.Length > 0 Then
                            If f_Tipo_Filtro(file, FilterFileType) = True Then
                                'o_fil.FullName
                                RaiseEvent eArchivoEncontrado(file) 'e_Archivo_Encontrado(o_fil.FullName, o_fil.Name.ToString() ,file.Length)
                            End If
                        Else
                            RaiseEvent eArchivoEncontrado(file) 'e_Archivo_Encontrado(o_fil.FullName , o_fil.Name.ToString(),file.Length)
                        End If

                    Next o_fil
                    p_lst_Archivos(o_dir.FullName, IncludeSubFolders, FilterFileType, False) 'GetFilesListLocal(StartFolder + o_dir.Name + sBSLASH , IncludeSubFolders , FilterFileType, false);

                Next o_dir
            End If

        Catch ex As Exception
            Throw ex
        Finally
            directoryinfo = Nothing
        End Try

    End Sub

    Private Function f_Tipo_Filtro(ByVal o_file As FileInfo, ByVal FilterFileType As String) As Boolean
        If o_file.Extension.ToLower() = FilterFileType.ToLower() Then
            Return True
        Else
            Return False
        End If
    End Function


End Class

