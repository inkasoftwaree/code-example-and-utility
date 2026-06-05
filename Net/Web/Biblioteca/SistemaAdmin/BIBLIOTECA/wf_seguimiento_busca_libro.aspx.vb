Option Strict On
Option Explicit On 
Imports UTILITARIO.Funciones
Partial Class wf_seguimiento_busca_libro
    Inherits PageBase
    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Me.Load
        If Page.IsPostBack = False Then
            ucEtiquetaMaterial1.pOcultar()
            EstadoPag(Request("estadoPag"))
            hdnID_SEGUIMIENTO.Value = Dame_Texto(Request("ID_SEGUIMIENTO"))
            hdnID_SEGUIMIENTO_DETALLE.Value = Dame_Texto(Request("ID_SEGUIMIENTO_DETALLE"))
            hdnID_MATERIAL.Value = Dame_Texto(Request("ID_MATERIAL"))
            trCANTIDAD_ORDENADA.Visible = False
            'If Estado = Estado_Actualizacion.Grabar Then
            'ElseIf Estado = Estado_Actualizacion.Editar Then
            '    'pCargarSeguimientoLibro()
            '    liMATERIAL_MONOGRAFICO.Visible = False
            '    liPUBLICACION_PERIODICA.Visible = False
            'End If
        Else
            If hdnBANDERA.Value = "GRABA" Then
                hdnBANDERA.Value = ""
                pGrabarSeguimientoLibro()
            End If
        End If
    End Sub

    'Private Sub pCargarSeguimientoLibro()
    '    Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
    '    Dim BE_SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
    '    Try
    '        BE_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = CType(hdnID_SEGUIMIENTO_DETALLE.Value, Integer)
    '        BE_SEGUIMIENTO_DETALLE = CType(BL_SEGUIMIENTO_DETALLE.id(BE_SEGUIMIENTO_DETALLE), BE.BE_SEGUIMIENTO_DETALLE)
    '        txtNU_CANTIDAD_ORDENADA.Value = Dame_Texto(BE_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA)
    '        hdnID_MATERIAL.Value = Dame_Texto(BE_SEGUIMIENTO_DETALLE.ID_MATERIAL)
    '        ucEtiquetaMaterial1.fCargarMaterial(BE_SEGUIMIENTO_DETALLE.ID_MATERIAL)
    '    Catch ex As Exception
    '        ShowErrorMessage(ex)
    '    Finally
    '        BL_SEGUIMIENTO_DETALLE.Dispose()
    '        BL_SEGUIMIENTO_DETALLE = Nothing
    '        BE_SEGUIMIENTO_DETALLE.Dispose()
    '        BE_SEGUIMIENTO_DETALLE = Nothing
    '    End Try
    'End Sub

    Private Sub pGrabarSeguimientoLibro()
        If Dame_Entero(hdnID_MATERIAL.Value) = 0 Then Err("Ingrese Material")
        If trCANTIDAD_ORDENADA.Visible = True And Dame_Entero(txtNU_CANTIDAD_ORDENADA.Value) = 0 Then Err("Ingrese Cantidad de Material")
        If Err() Then Exit Sub
        Dim BL_SEGUIMIENTO_DETALLE As New BL.BL_SEGUIMIENTO_DETALLE
        Dim SEGUIMIENTO_DETALLE As New BE.BE_SEGUIMIENTO_DETALLE
        Try
            SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO = Dame_Entero(hdnID_SEGUIMIENTO.Value)
            SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO_DETALLE = Dame_Entero(hdnID_SEGUIMIENTO_DETALLE.Value)
            SEGUIMIENTO_DETALLE.ID_MATERIAL = Dame_Entero(hdnID_MATERIAL.Value)
            SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA = Dame_Entero(txtNU_CANTIDAD_ORDENADA.Value)
            If trCANTIDAD_ORDENADA.Visible = False Then
                SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA = -1
            Else
                SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA = Dame_Entero(txtNU_CANTIDAD_ORDENADA.Value)
            End If

            If Me.Estado = Estado_Actualizacion.Grabar Then
                hdnID_SEGUIMIENTO_DETALLE.Value = Dame_Texto(BL_SEGUIMIENTO_DETALLE.ADD(SEGUIMIENTO_DETALLE))
            End If

            pConfirmacion("wf_seguimiento_libro.aspx", "Se Agrego el Registro", "BUSCA", True)

        Catch ex As Exception
            ShowErrorMessage(ex)
        Finally
            BL_SEGUIMIENTO_DETALLE.Dispose()
            BL_SEGUIMIENTO_DETALLE = Nothing
            SEGUIMIENTO_DETALLE.Dispose()
            SEGUIMIENTO_DETALLE = Nothing
        End Try
    End Sub

    Private Sub ucBuscarMaterial1_eMateriaSeleccionado(ByVal BE_MATERIAL As BE.BE_MATERIAL) Handles ucBuscarMaterial1.eMateriaSeleccionado
        ucEtiquetaMaterial1.pPintar(BE_MATERIAL, False)
        txtNU_CANTIDAD_ORDENADA.Value = "0"
        hdnID_MATERIAL.Value = Dame_Texto(BE_MATERIAL.ID_MATERIAL)
        If BE_MATERIAL.ID_TIPO_MATERIAL = 3 Then
            trCANTIDAD_ORDENADA.Visible = False
        ElseIf BE_MATERIAL.ID_TIPO_MATERIAL = 1 Then
            trCANTIDAD_ORDENADA.Visible = True
        End If
    End Sub

End Class


