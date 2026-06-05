Option Explicit On
Option Strict On
Imports UTILITARIO.Funciones
Partial Public Class ucEtiquetaMaterial
    Inherits System.Web.UI.UserControl
    Public Event eError(ByVal ex As Exception)
    Public Sub pOcultar()
        tblMONOGRAFICO.Visible = False
        tblPUBLICACION.Visible = False
    End Sub
    Public Property ID_MATERIAL() As Integer
        Get
        End Get
        Set(ByVal value As Integer)
            fCargarMaterial(value)
        End Set
    End Property
    Public Property ID_MATERIAL_X_ADQUISICION() As Integer
        Get
        End Get
        Set(ByVal value As Integer)
            fCargarMaterialXAdquisicion(value)
        End Set
    End Property
    Public Function fCargarMaterialXAdquisicion(ByVal ID_ADQUISICION As Integer) As BE.BE_MATERIAL
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Try
            tblMONOGRAFICO.Visible = False
            tblPUBLICACION.Visible = False
            BE_MATERIAL.ID_ADQUISICION = Dame_Entero(ID_ADQUISICION)
            BE_MATERIAL = BL_MATERIAL.LST_X_ADQUISICION(BE_MATERIAL)
            pPintar(BE_MATERIAL, True)
            Return BE_MATERIAL
        Catch ex As Exception
            RaiseEvent eError(ex)
            Return Nothing
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Function

    Public Function fCargarMaterial(ByVal ID_MATERIAL As Integer) As BE.BE_MATERIAL
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Try
            tblMONOGRAFICO.Visible = False
            tblPUBLICACION.Visible = False
            BE_MATERIAL.ID_MATERIAL = Dame_Entero(ID_MATERIAL)
            BE_MATERIAL = BL_MATERIAL.ID(BE_MATERIAL)
            pPintar(BE_MATERIAL, False)
            Return BE_MATERIAL
        Catch ex As Exception
            RaiseEvent eError(ex)
            Return Nothing
        Finally
            BL_MATERIAL.Dispose()
            BL_MATERIAL = Nothing
            BE_MATERIAL.Dispose()
            BE_MATERIAL = Nothing
        End Try
    End Function

    Public Sub pPintar(ByRef BE_MATERIAL As BE.BE_MATERIAL, ByVal FL_ADQUISICION As Boolean)
        Dim sbSIGNATURA As New System.Text.StringBuilder("")
        Try
            tblMONOGRAFICO.Visible = False
            tblPUBLICACION.Visible = False
            trADQUISICION_MONOGRAFICO_1.Visible = False
            trADQUISICION_MONOGRAFICO_2.Visible = False
            trADQUISICION_PUBLICACION_1.Visible = False
            trADQUISICION_PUBLICACION_2.Visible = False
            If BE_MATERIAL.ID_TIPO_MATERIAL = 1 Then
                tdID_MATERIAL_MONOGRAFICO.InnerText = fCerosIzquierda(BE_MATERIAL.ID_MATERIAL, QT_CEROS_MATERIAL)
                'If Dame_Entero(BE_MATERIAL.SIG_FG_COLECCION).Equals(1) Then
                '    sbSIGNATURA.Append(BE_MATERIAL.SIG_TX_PREFIJO & "/")
                'End If
                'If Not Dame_Texto(BE_MATERIAL.SIG_TX_CLASIFICACION) Is Nothing Then
                '    sbSIGNATURA.Append(BE_MATERIAL.SIG_TX_CLASIFICACION & "/")
                'End If

                'If Not Dame_Texto(BE_MATERIAL.SIG_TX_NOTACION_INTERNA) Is Nothing Then
                '    sbSIGNATURA.Append(BE_MATERIAL.SIG_TX_NOTACION_INTERNA & "/")
                'End If

                'If Not Dame_Texto(BE_MATERIAL.SIG_TX_NUM_EDICION) Is Nothing Then
                '    sbSIGNATURA.Append(BE_MATERIAL.SIG_TX_NUM_EDICION & "/")
                'End If
                'If Not Dame_Texto(BE_MATERIAL.SIG_TX_ANO) Is Nothing Then
                '    sbSIGNATURA.Append(BE_MATERIAL.SIG_TX_ANO.ToString & "/")
                'End If
                'If sbSIGNATURA.Length > 0 Then
                '    sbSIGNATURA.Remove(sbSIGNATURA.Length - 1, 1)
                'End If
                'lblSIGNATURA.InnerText = sbSIGNATURA.ToString

                tdTITULO_MONOGRAFICO.InnerText = BE_MATERIAL.TX_TITULO_MATERIAL
                tdAUTOR.InnerText = BE_MATERIAL.TX_AUTOR_MATERIAL

                tblMONOGRAFICO.Visible = True
                If FL_ADQUISICION = True Then
                    trADQUISICION_MONOGRAFICO_1.Visible = True
                    trADQUISICION_MONOGRAFICO_2.Visible = True
                    tdNU_ADQUISICION_L.InnerHtml = fCerosIzquierda(BE_MATERIAL.NU_ADQUISICION, QT_CEROS_ADQUISICION)
                    tdFE_ADQUISICION_L.InnerText = Fecha(BE_MATERIAL.FE_ADQUISICION)
                    tdTX_UBICACION_L.InnerText = BE_MATERIAL.TX_UBICACION
                End If
            ElseIf BE_MATERIAL.ID_TIPO_MATERIAL = 3 Then
                tdID_MATERIAL_PUBLICACION.InnerText = fCerosIzquierda(BE_MATERIAL.ID_MATERIAL, QT_CEROS_MATERIAL)
                tdTITULO_PUBLICACION.InnerText = BE_MATERIAL.TX_TITULO_MATERIAL
                tdLUGAR.InnerText = BE_MATERIAL.PIE_TX_CIUDAD
                tdEDITOR.InnerText = BE_MATERIAL.PUB_PERIODICA_TX_EDITOR
                tdPERIODICIDAD.InnerText = BE_MATERIAL.TX_PERIODICIDAD
                tblPUBLICACION.Visible = True
                If FL_ADQUISICION = True Then
                    trADQUISICION_PUBLICACION_1.Visible = True
                    trADQUISICION_PUBLICACION_2.Visible = True
                    tdNU_ADQUISICION_PP.InnerHtml = fCerosIzquierda(BE_MATERIAL.NU_ADQUISICION, QT_CEROS_ADQUISICION)
                    tdTX_ANO_PP.InnerText = BE_MATERIAL.TX_ANO
                    tdPERIODO_PP.InnerText = BE_MATERIAL.TX_PERIODO
                    tdTX_UBICACION_PP.InnerText = BE_MATERIAL.TX_UBICACION
                End If
            End If
        Catch ex As Exception
            RaiseEvent eError(ex)
        End Try
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            If Dame_Texto(tdID_MATERIAL_MONOGRAFICO.InnerText) Is Nothing Then
                tblMONOGRAFICO.Visible = False
            End If
            If Dame_Texto(tdID_MATERIAL_PUBLICACION.InnerText) Is Nothing Then
                tblPUBLICACION.Visible = False
            End If


        End If
    End Sub
  
End Class