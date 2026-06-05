Option Strict On
Option Explicit On
Imports System
Imports System.Diagnostics
Imports System.Xml
Imports System.Xml.XPath
Imports System.Configuration.ConfigurationManager
Imports System.IO, WinSCP
Imports JNE.UTILITARIO.Funciones, JNE.BE.BN.FTP, JNE.BL.BN.FTP
Module Module1
    'Private o_Correo As JNE.UTILITARIO.Correo_WEB_DAV
    Private NO_UNIDAD_VIRTUAL As String = ""
    Private NO_DIRETORIO_TEMPORAL As String = ""
    Private NO_RUTA_ARCHIVOS As String = ""
    Private FILE_COL As New List(Of FileInfo)

    Private Property Protocol As Object

    Sub Main()

        NO_UNIDAD_VIRTUAL = AppSettings("NO_UNIDAD_VIRTUAL")
        NO_DIRETORIO_TEMPORAL = AppSettings("NO_DIRETORIO_TEMPORAL") '

        'o_Correo = New JNE.UTILITARIO.Correo_WEB_DAV

        pCargarArchivo()
        Console.ReadLine()
    End Sub


    Private Sub pCargarArchivo()
        Try
            'o_Correo.TX_ASUNTO = "FTP - Detalle de la Carga"

            Console.WriteLine("SFTP del Banco de la Nación ... a continuación la descarga de recaudaciónes ...")

            Dim sessionOptions As New SessionOptions
            With sessionOptions
                .Protocol = WinSCP.Protocol.Sftp
                .HostName = Dame_Texto(AppSettings("NO_SERVIDOR_FTP"))
                .UserName = Dame_Texto(AppSettings("NO_USUARIO_FTP"))
                .Password = Dame_Texto(AppSettings("NO_CLAVE_FTP"))
                .PortNumber = Dame_Entero(AppSettings("NO_PUERTO_FTP"))
                .SshHostKey = Dame_Texto(AppSettings("NO_HOST_KEY"))
            End With

            Using session As Session = New Session
                Console.WriteLine("Conectándose con el sérvidor: " & AppSettings("NO_SERVIDOR_FTP") & ":" & AppSettings("NO_PUERTO_FTP") & "@" & AppSettings("NO_USUARIO_FTP") & " ...")
                'Connect
                session.Open(sessionOptions)

                Dim DIRECTORIO As RemoteDirectoryInfo = session.ListDirectory("/out/")
                Console.WriteLine("Buscando archívos nuevos ...")

                Dim transferOptions As New TransferOptions
                transferOptions.TransferMode = TransferMode.Binary
                Dim transferResult As TransferOperationResult
                For Each FILE As RemoteFileInfo In DIRECTORIO.Files
                    If FILE.IsDirectory = False Then
                        'If FILE.Name.Substring(0, 4) = "REPA" Then
                        If System.IO.File.Exists(NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL & FILE.Name) = False Then
                            transferResult = session.GetFiles("/out/" & FILE.Name, NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL, False, transferOptions)
                            Dim ARCHIVO_COPIADO As New FileInfo(NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL & FILE.Name)
                            FILE_COL.Add(ARCHIVO_COPIADO)
                            Console.WriteLine("Se encontró el archívo: " & FILE.Name & ", se copió al directorio temporal " & NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL)
                        End If
                        'End If
                    End If
                Next
                'transferResult.Check()
                '' Print results
                'Dim transfer As TransferEventArgs
                'For Each transfer In transferResult.Transfers
                '    Console.WriteLine("Upload of {0} succeeded", transfer.FileName)
                'Next

            End Using

            If FILE_COL.Count > 0 Then
                Esperar_Segundos(2)
                pCargarArchivosABaseDatos()
            Else
                Console.WriteLine("No se encontrarón archivos nuevos ...")
            End If


        Catch ex As Exception
            Console.WriteLine(ex.ToString)
            '   o_Correo.TX_ASUNTO = "FTP Error - Error no controlado"
        Finally
            Console.WriteLine("Fin.- Se termino el proceso de Carga.")
            'o_Correo.TX_CONTENIDO = "</p></body></html>"
            'o_Correo.Enviar()

            'o_Correo.Dispose()
            'o_Correo = Nothing

        End Try
    End Sub

    Private Function p_Verificar_Carpeta_Ano(ByVal tx_ano As String) As Boolean
        If Directory.Exists(NO_UNIDAD_VIRTUAL & NO_RUTA_ARCHIVOS & tx_ano) = False Then
            Directory.CreateDirectory(NO_UNIDAD_VIRTUAL & NO_RUTA_ARCHIVOS & tx_ano)
            Return True
        Else
            Return True
        End If
    End Function

    Private Function p_Verificar_Carpeta_Mes(ByVal tx_ano As String, ByVal tx_mes As String) As Boolean
        If Directory.Exists(NO_UNIDAD_VIRTUAL & NO_RUTA_ARCHIVOS & tx_ano & "\" & tx_mes) = False Then
            Directory.CreateDirectory(NO_UNIDAD_VIRTUAL & NO_RUTA_ARCHIVOS & tx_ano & "\" & tx_mes)
            Return True
        Else
            Return True
        End If
    End Function

    Private Function f_Leer_Archivo(ByVal FILE As System.IO.FileInfo) As BE_PROCESO
        Dim PROCESO As New BE_PROCESO
        Try
            Dim o_leer_txt As StreamReader = System.IO.File.OpenText(FILE.FullName)
            Dim tx_nu_registro As String = ""
            Dim tx_nu_total_entero As String = ""
            Dim tx_nu_total_decimal As String = ""
            Dim tx_linea As String = ""
            Dim tx_ultima_linea As String = ""
            Dim tx_fecha As String = ""
            Dim fl_primer_registro As Boolean = True
            Do While o_leer_txt.Peek <> -1
                PROCESO.FL_ARCHIVO_SIN_REGISTROS = False
                tx_linea = o_leer_txt.ReadLine()
                If tx_linea.Trim.Length > 0 Then
                    If tx_linea.Substring(0, 5) = "99999" Then
                        tx_ultima_linea = tx_linea
                    Else
                        If fl_primer_registro = True Then
                            fl_primer_registro = False
                        Else
                            If Not tx_fecha = tx_linea.Substring(48, 8) Then
                                PROCESO.FL_MES_DIFERENTE = True
                                Return PROCESO
                            End If
                        End If
                        tx_fecha = tx_linea.Substring(48, 8)
                    End If
                End If
            Loop
            o_leer_txt.Close()
            o_leer_txt.Dispose()
            o_leer_txt = Nothing
            If PROCESO.FL_ARCHIVO_SIN_REGISTROS = False Then
                If tx_ultima_linea.Trim.Length > 0 Then
                    tx_nu_total_entero = tx_ultima_linea.Substring(35, 11)
                    tx_nu_total_decimal = tx_ultima_linea.Substring(46, 2)
                    tx_nu_registro = tx_ultima_linea.Substring(56 - 7, 7)
                End If
                PROCESO.ID_USU_CRE = 0
                PROCESO.TX_FECHA_ARCHIVO = tx_fecha
                PROCESO.TX_FECHA_PROCESO = tx_fecha
                PROCESO.TX_HORA_PROCESO = "120000"
                PROCESO.QT_REGISTRO_CAL = 0
                PROCESO.QT_REGISTRO = CType(tx_nu_registro, Integer)
                PROCESO.SS_TOTAL = Dame_Decimal(tx_nu_total_entero) + Dame_Decimal("." & tx_nu_total_decimal)
                PROCESO.TX_NOMBRE_ARCHIVO = FILE.Name
            End If
            Return PROCESO
        Catch ex As Exception
            Throw ex
        Finally
            'PROCESO.Dispose()
            PROCESO = Nothing
        End Try
    End Function

    Private Sub pCargarArchivosABaseDatos()
        Dim BL_PROCESO As New BL_PROCESO
        Dim BL_VALIDACIONES As New BL_VALIDACIONES
        Dim BL_DETALLE_DATA_TMP As New BL_DETALLE_DATA_TMP
        Try
            'Dim I As Integer = 0
            For Each File As System.IO.FileInfo In FILE_COL
                If File.Name.Contains("REPA") Then
                    Dim PROCESO As BE_PROCESO = f_Leer_Archivo(File)
                    'Verificar si ya se ingreso el Proceso
                    Dim PROCESO_CARGADO As New BE_PROCESO
                    PROCESO_CARGADO.TX_FECHA_PROCESO = PROCESO.TX_FECHA_PROCESO
                    PROCESO_CARGADO = BL_PROCESO.LST_X_FECHA(PROCESO_CARGADO)
                    If PROCESO_CARGADO Is Nothing Then
                        'If File.Name.Substring(0, 4) = "REPA" Then
                        Console.WriteLine("Realizando la Carga del archivo: " & File.Name & " ...")
                        'Verificar si tiene meses diferentes
                        If PROCESO.FL_MES_DIFERENTE = True Then
                            Console.WriteLine("Error - Meses Diferentes : El Archivo " & PROCESO.TX_NOMBRE_ARCHIVO & ", contiene registros con meses diferentes, por lo tanto no se llego a ingresar en la Base de datos, revisar para su ingreso ... ")
                            GoTo 10
                        End If

                        If PROCESO.FL_ARCHIVO_SIN_REGISTROS = True Then
                            Console.WriteLine("Error - El archivo No contiene registros ... ")
                            GoTo 10
                        End If

                        'Fin Verificar si tiene meses diferentes
                        If p_Verificar_Carpeta_Ano(PROCESO.TX_ANO) = True Then
                            If p_Verificar_Carpeta_Mes(PROCESO.TX_ANO, PROCESO.TX_MES) = True Then
                                System.IO.File.Copy(File.FullName, NO_UNIDAD_VIRTUAL & "\" & PROCESO.TX_ANO & "\" & PROCESO.TX_MES & "\" & File.Name)
                                Console.WriteLine("Archivo " & PROCESO.TX_NOMBRE_ARCHIVO & ", copiado de " & NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL & " (Carpeta temporal) al " & NO_UNIDAD_VIRTUAL & NO_RUTA_ARCHIVOS & PROCESO.TX_ANO & "\" & PROCESO.TX_MES & "\" & " (Carpeta respectiva) .. <br />")
                            End If
                        End If

                        BL_PROCESO.ADD(PROCESO)
                        BL_DETALLE_DATA_TMP.DEL()
                        Esperar_Segundos(3)
                        Dim nu_retorno As Integer = Microsoft.VisualBasic.Shell("SQLLDR parfile=param.par data='" & NO_UNIDAD_VIRTUAL & NO_DIRETORIO_TEMPORAL & File.Name & "'", Microsoft.VisualBasic.AppWinStyle.Hide, True, 70000)        'devolver el control despues de un minuto
                        If nu_retorno = 0 Then
                            'Se realizo la carga al temporal con exito
                            Dim tx_archivo_log_error As String = File.Name.ToString.Substring(0, File.Name.ToString.Length - 3) + "bad"
                            Dim checkFile As String
                            checkFile = Microsoft.VisualBasic.Dir$(tx_archivo_log_error) 'Verificamos si el archivo .bad existe
                            If checkFile = tx_archivo_log_error.Substring(tx_archivo_log_error.LastIndexOf("\") + 1) Then
                                Console.WriteLine("Error al cargar: Los errores de carga se visualizan en el archivo " & tx_archivo_log_error & " ... ")
                            Else
                                Console.WriteLine("El archivo se cargo correctamente a la tabla temporal de la Base de Datos ...  ")
                            End If
                            Esperar_Segundos(3)
                            BL_VALIDACIONES.Copia_Data()
                            Esperar_Segundos(3)
                            BL_VALIDACIONES.Calcula_Resumen()
                        Else
                            Console.WriteLine("Tiempo de espera de la carga agotado...Carga abortada ...")
                        End If
                        ' End If
                    Else
                        If Not PROCESO_CARGADO.QT_REGISTRO = PROCESO_CARGADO.QT_REGISTRO_CAL Then
                            Console.WriteLine("Error - Archivo cargado Incorrectamente - El archivo " & File.Name & " Contiene diferencias de cantidades de registro y Montos ... ")
                        End If
                    End If

10:
                    PROCESO.Dispose()
                    PROCESO = Nothing
                End If
            Next
        Catch ex As Exception
            Console.WriteLine(ex.ToString)
        Finally
            BL_VALIDACIONES.Dispose()
            BL_VALIDACIONES = Nothing
            BL_DETALLE_DATA_TMP.Dispose()
            BL_DETALLE_DATA_TMP = Nothing
            BL_PROCESO.Dispose()
            BL_PROCESO = Nothing
        End Try

    End Sub

    Private Sub Esperar_Segundos(ByVal qt_segundos As Double)
        ' Esperar los segundos indicados
        ' Crear la cadena para convertir en TimeSpan
        Dim s As String = "0.00:00:" & qt_segundos.ToString.Replace(",", ".")
        Dim ts As TimeSpan = TimeSpan.Parse(s)
        ' Añadirle la diferencia a la hora actual
        Dim t1 As DateTime = DateTime.Now.Add(ts)
        ' Esta asignación solo es necesaria 
        ' si la comprobación se hace al principio del bucle
        Dim t2 As DateTime = DateTime.Now
        ' Mientras no haya pasado el tiempo indicado
        Do While t2 < t1
            ' Un respiro para el sitema
            System.Windows.Forms.Application.DoEvents()
            ' Asignar la hora actual
            t2 = DateTime.Now
        Loop
    End Sub

End Module
