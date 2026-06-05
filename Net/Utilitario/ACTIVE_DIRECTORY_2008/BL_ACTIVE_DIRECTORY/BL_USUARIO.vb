Option Strict On
Option Explicit On 
Imports JNE.BE.ACTIVE_DIRECTORY, JNE.DA.ACTIVE_DIRECTORY, JNE.UTILITARIO.Funciones, JNE.UTILITARIO
Imports Oracle.DataAccess.Client
Imports Oracle.DataAccess.Types
Imports System.IO
Imports System.Text
Public Class BL_USUARIO
    Inherits BL_BASE
    Private data As DA_USUARIO
    Public Function ADD(ByVal USUARIO As BE_USUARIO) As Integer
        Try
            Return data.ADD(USUARIO)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub EDIT(ByVal USUARIO As BE_USUARIO)
        Try
            data.EDIT(USUARIO)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub ALL_DEL(ByVal USUARIO As BE_USUARIO)
        Try
            data.ALL_DEL(USUARIO)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function ID(ByVal USUARIO As BE_USUARIO) As BE_USUARIO
        Dim _ITEM As New BE_USUARIO
        Dim cn As New OracleConnection(data.TX_ESQUEMA)
        Dim dr As OracleDataReader = Nothing
        Try
            dr = data.ID(cn, USUARIO)
            _ITEM.FL_ENCONTRADO = False
            If dr.Read Then
                _ITEM.FL_ENCONTRADO = True
                _ITEM.TX_NOMBRE = Dame_Texto(dr("TX_NOMBRE"))
                _ITEM.TX_INICIALES = Dame_Texto(dr("TX_INICIALES"))
                _ITEM.TX_APELLIDO = Dame_Texto(dr("TX_APELLIDO"))
                _ITEM.TX_NOM_PRINCIPAL = Dame_Texto(dr("TX_NOM_PRINCIPAL"))
                _ITEM.TX_POSTAL = Dame_Texto(dr("TX_POSTAL"))
                _ITEM.TX_EMAIL_PERSONAL = Dame_Texto(dr("TX_EMAIL_PERSONAL"))
                _ITEM.TX_DIRECCION_PERSONAL = Dame_Texto(dr("TX_DIRECCION_PERSONAL"))
                _ITEM.TX_TITULO = Dame_Texto(dr("TX_TITULO"))
                _ITEM.TX_TELEFONO_PERSONAL = Dame_Texto(dr("TX_TELEFONO_PERSONAL"))
                _ITEM.TX_TELEFONO_OFICINA = Dame_Texto(dr("TX_TELEFONO_OFICINA"))
                _ITEM.TX_CELULAR = Dame_Texto(dr("TX_CELULAR"))
                _ITEM.TX_FAX = Dame_Texto(dr("TX_FAX"))
                _ITEM.TX_EMAIL = Dame_Texto(dr("TX_EMAIL"))
                _ITEM.TX_URL = Dame_Texto(dr("TX_URL"))
                _ITEM.TX_RUTA_DOMINIO = Dame_Texto(dr("TX_RUTA_DOMINIO"))
                _ITEM.TX_NAT_GUID_USUARIO = Dame_Texto(dr("TX_NAT_GUID_USUARIO"))
                _ITEM.NU_LOGEADAS = Dame_Entero(dr("NU_LOGEADAS"))
                _ITEM.NU_CLAVES_INCORRECTAS = Dame_Entero(dr("NU_CLAVES_INCORRECTAS"))
                _ITEM.TX_DESCRIPCION = Dame_Texto(dr("TX_DESCRIPCION"))
                _ITEM.TX_NAME = Dame_Texto(dr("TX_NAME"))
                _ITEM.TX_USUARIO = Dame_Texto(dr("TX_USUARIO"))
                _ITEM.ID_TIPO_USUARIO = Dame_Texto(dr("ID_TIPO_USUARIO"))
                _ITEM.ID_USUARIO = Dame_Entero(dr("ID_USUARIO"))
                _ITEM.ID_SEXO = Dame_Texto(dr("ID_SEXO"))
                _ITEM.ID_CONTRATO = Dame_Entero(dr("ID_CONTRATO"))
                _ITEM.ID_ESTADO_CIVIL = Dame_Entero(dr("ID_ESTADO_CIVIL"))
                _ITEM.ID_CARGO = Dame_Entero(dr("ID_CARGO"))
                _ITEM.TX_DNI = Dame_Texto(dr("TX_DNI"))
                _ITEM.TX_NAT_GUID_UNI_ORGANIZACIONAL = Dame_Texto(dr("TX_NAT_GUID_UNI_ORGANIZACIONAL"))
                _ITEM.ID_PROFESION = Dame_Entero(dr("ID_PROFESION"))
            End If
            Return _ITEM
        Catch ex As Exception
            Throw ex
        Finally
            pCerrarDR(CN, dr)
        End Try
    End Function



    'Public Function lst_excel(ByVal USUARIO As Active_Directory.USUARIO) As Object
    '    Dim I As Integer = 0
    '    Try
    '        Dim dt As DataTable = CType(data.lst(USUARIO), DataTable)

    '        dt.DefaultView.Sort = "tx_usuario"

    '        Dim dv As DataView = dt.DefaultView

    '        Dim sb As StringBuilder = New StringBuilder



    '        'trf_usuario.id_usuario,
    '        '                         DECODE (trf_usuario.id_tip_usu,
    '        '            '1', 'Active Directory',
    '        '            '0', 'Ingresado manualmente'
    '        '                                ) AS tx_tipo_usuario,

    '        '                        trf_usuario.id_tip_usu,
    '        '            trf_usuario.tx_nombre()
    '        '                         || ' '
    '        '                         || trf_usuario.tx_apellido AS tx_nombre_completo,
    '        '						 trf_usuario.tx_email,
    '        '                         trf_usuario.fg_est_reg, trf_usuario.tx_usuario,
    '        '                         TO_CHAR (trf_usuario.fe_creaci,
    '        '            'dd/MM/yyyy'
    '        '                                 ) AS fe_creaci,
    '        '            '9' || 'X' || trf_usuario.fg_activo AS tx_activo,

    '        '                         DECODE (trf_usuario.fg_activo,
    '        '            '1', 'Activo',
    '        '            '0', 'Desactivado'
    '        '                                ) AS tx_estado_activo,
    '        '                         trf_usuario.fg_activo,
    '        '                         CASE
    '        '                            WHEN TO_CHAR (trf_usuario.fe_expira,
    '        '            'dd/MM/yyyy'
    '        '                                         ) = '01/01/0001'
    '        '                               THEN ''
    '        '                            ELSE TO_CHAR (trf_usuario.fe_expira, 'dd/MM/yyyy')
    '        '                         END AS fe_expira,
    '        '                         trf_usuario.nat_guid,
    '        '            f_v_uni_org()
    '        '                                  (trf_usuario.nat_guid_uni_org)
    '        '                                                               AS tx_uni_org,
    '        '                         f_grupo (trf_usuario.nat_guid) AS tx_grupo,
    '        '            '9' || 'X' || trf_usuario.fg_est_reg AS tx_est_reg,
    '        '                         trf_parametro.tx_nombre AS tx_estado

    '        sb.Append("<table style='BORDER-RIGHT: #000000 thin solid; BORDER-TOP: #000000 thin solid; BORDER-LEFT: #000000                thin solid; BORDER-BOTTOM: #000000 thin solid' cellspacing='0' border='1'>")

    '        sb.Append("<tr style='font-family: Verdana,Arial, Helvetica, sans-serif; font-size: 12pt;font-weight: normal;color: #E8F8FF;vertical-align: middle;text-align: center;background-color: #00086E;text-decoration:none'>")

    '        sb.Append(String.Concat(Traslado("<td>N°</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Tipo Usuario</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Nombre completo</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Email</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Usuario</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Fecha creación</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Estado</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Fecha expiración</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Unidad Organizacional</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Grupos</td>")))
    '        sb.Append(String.Concat(Traslado("<td>Habilitado</td>")))
    '        sb.Append("</tr>")
    '        Dim tx_color As String = ""
    '        Dim tx_color_fuente As String = ""

    '        For I = 0 To dv.Count - 1
    '            'If dv(I)("tx_causal").ToString <> "" Then

    '            'tx_color = "background-color: #ffff00"
    '            'tx_color_fuente = "color: #00376F"
    '            'If dv(I)("fg_sit_reg").ToString.Trim = "9" Then
    '            '    If dv(I)("id_cargo").ToString = "1" Or dv(I)("id_cargo").ToString = "5" Or dv(I)("id_cargo").ToString = "7" Then
    '            '        tx_color = "background-color: #ffff00"
    '            '    Else
    '            '        tx_color = "background-color:  #FFFFFF"
    '            '    End If
    '            'End If

    '            'If Not dv(I)("fg_est_reg").ToString.Trim = "9" Then
    '            '    If dv(I)("id_cargo").ToString = "1" Or dv(I)("id_cargo").ToString = "5" Or dv(I)("id_cargo").ToString = "7" Then
    '            '        tx_color = "background-color: #adff2f"
    '            '    Else
    '            '        tx_color = "background-color: #d2b48c"
    '            '    End If

    '            '    If Convert.ToInt32(dv(I)("id_causal")) > 0 Then
    '            '        tx_color_fuente = "COLOR: #ff0000" 'Con causal
    '            '    End If

    '            'End If

    '            sb.Append("<tr style='font-family: Arial, Helvetica, sans-serif;font-size: 12pt;font-weight: normal;vertical-align: middle;" & tx_color & ";" & tx_color_fuente & ";height: 20px'>")
    '            sb.Append(String.Concat("<td>", I + 1, "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_tipo_usuario").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_nombre_completo").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_email").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_usuario").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("fe_creaci").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_estado_activo").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("fe_expira").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_uni_org").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_grupo").ToString), "</td>"))
    '            sb.Append(String.Concat("<td>", Traslado(dv(I)("tx_estado").ToString), "</td>"))
    '            sb.Append("</tr>")
    '            'End If
    '        Next
    '        sb.Append("</table>")
    '        Return sb.ToString
    '    Catch ex As Exception
    '        Throw ex
    '    End Try


    'End Function

    Public Sub New()
        data = New DA_USUARIO
    End Sub
    Public Overloads Sub Dispose()
        data.Dispose()
        data = Nothing
        MyBase.Finalize()
        MyBase.Dispose()
    End Sub
End Class