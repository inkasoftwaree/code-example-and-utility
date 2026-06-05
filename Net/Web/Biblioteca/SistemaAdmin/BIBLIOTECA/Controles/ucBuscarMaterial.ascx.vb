Option Explicit On
Option Strict On
Imports UTILITARIO.Funciones
Public Enum eADQUISICIONES
    eTODOS_LOS_MATERIALES = 0
    eMATERIALES_CON_ADQUISICIONES = 1
End Enum
Public Enum eSELECCION
    eSELECCIONAR_MATERIAL = 1
    eSELECCIONAR_ADQUISICION = 2
End Enum
Partial Public Class ucBuscarMaterial
    Inherits System.Web.UI.UserControl
    Public Event eMateriaSeleccionado(ByVal BE_MATERIAL As BE.BE_MATERIAL)
    Public Event eAdquisicionSeleccionado(ByVal BE_MATERIAL As BE.BE_MATERIAL)
    Public Event eError(ByVal ex As Exception)
    Public WriteOnly Property TIPO_SELECCION() As eSELECCION
        Set(ByVal value As eSELECCION)
            If value = eSELECCION.eSELECCIONAR_ADQUISICION Then
                hdnTIPO_CONSULTA.Value = "2"
            ElseIf value = eSELECCION.eSELECCIONAR_MATERIAL Then
                hdnTIPO_CONSULTA.Value = "1"
            End If
        End Set
    End Property
    Public WriteOnly Property ADQUISICIONES() As eADQUISICIONES
        Set(ByVal value As eADQUISICIONES)
            If value = eADQUISICIONES.eMATERIALES_CON_ADQUISICIONES Then
                hdnADQUISICION.Value = "1"
            ElseIf value = eSELECCION.eSELECCIONAR_MATERIAL Then
                hdnADQUISICION.Value = "0"
            End If
        End Set
    End Property
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If hdnBANDERA.Value = "SELECCIONMATERIAL" Then
            hdnBANDERA.Value = ""
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            pMaterial(Dame_Entero(IL(0)))
        ElseIf hdnBANDERA.Value = "SELECCIONADQUISICION" Then
            hdnBANDERA.Value = ""
            Dim IL As IList = hdnCODIGO.Value.Split(Convert.ToChar("X"))
            pMaterialXAdquisicion(Dame_Entero(IL(1)))
        End If
    End Sub
    Private Sub pMaterial(ByVal ID_MATERIAL As Integer)
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Try
            BE_MATERIAL.ID_MATERIAL = ID_MATERIAL
            RaiseEvent eMateriaSeleccionado(BL_MATERIAL.ID(BE_MATERIAL))
        Catch ex As Exception
            RaiseEvent eError(ex)
        Finally
            BE_MATERIAL.Dispose()
            BL_MATERIAL.Dispose()
        End Try

    End Sub
    Private Sub pMaterialXAdquisicion(ByVal ID_ADQUISICION As Integer)
        Dim BE_MATERIAL As New BE.BE_MATERIAL
        Dim BL_MATERIAL As New BL.BL_MATERIAL
        Try
            BE_MATERIAL.ID_ADQUISICION = ID_ADQUISICION
            RaiseEvent eAdquisicionSeleccionado(BL_MATERIAL.LST_X_ADQUISICION(BE_MATERIAL))
        Catch ex As Exception
            RaiseEvent eError(ex)
        Finally
            BE_MATERIAL.Dispose()
            BL_MATERIAL.Dispose()
        End Try
    End Sub
End Class