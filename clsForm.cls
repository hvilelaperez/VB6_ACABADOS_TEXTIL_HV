VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mConnect As String

Private Declare Function PutFocus Lib "user32" Alias "SetFocus" (ByVal hwnd As Long) As Long
Public Property Get ConnectEmpresa() As String
    ConnectEmpresa = cCONNECT
End Property

Public Property Get Language() As Integer
    Language = iLanguage
End Property
Public Property Let Language(ByVal vNewValue As Integer)
    iLanguage = vNewValue
End Property

Public Property Get PARENT() As Object
    Set PARENT = oParent
End Property

Public Property Let PARENT(ByVal vNewValue As Object)
    Set oParent = vNewValue
End Property

Public Property Let Rutas(ByVal mRutas As Variant)
    vRuta = mRutas
End Property
Public Property Get Rutas()
    Rutas = vRuta
End Property
Public Property Let Cod_Empresa(ByVal mCod_Empresa As String)
    vemp1 = mCod_Empresa
    vemp = mCod_Empresa
    bCargaConexion = True
End Property
Public Property Let Cod_Perfil(ByVal mCod_Perfil As String)
    vper = mCod_Perfil
End Property
Public Property Let Cod_Opcion(ByVal mCod_Opcion As String)
    'gsCod_Opcion = mCod_Opcion
End Property
Public Property Let Key_Node(ByVal mKey_Node As String)
    'gsKey_Node = mKey_Node
End Property
Public Property Let Permisos(ByVal mPermisos As String)
    'gsPermisos = mPermisos
End Property
Public Property Let Nom_Empresa(ByVal vNewValue As String)
    'gsNomEmpresa = vnewvalue
End Property
Public Property Let Nom_Aplicacion(ByVal vNewValue As String)
    'gsNomAplicacion = vnewvalue
End Property
Public Property Let Nom_Opcion(ByVal vNewValue As String)
    vNomFor = vNewValue
End Property
Public Property Let UserName(ByVal vNewValue As String)
    vusu = vNewValue
End Property
Public Property Get UserName() As String
    UserName = vusu
End Property
Public Property Let ConnectEmpresa(ByVal vNewValue As String)
    mConnect = vNewValue
    cCONNECT = mConnect
End Property
Public Property Let ConnectSeguridad(ByVal vNewValue As String)
    cSEGURIDAD = vNewValue
End Property
Public Function GetForm(sFormName) As Object
    sFormName = Trim(UCase(sFormName))
    Select Case sFormName
        Case "FRMPRODUCCIONACABADOS"
            Set GetForm = New frmProduccionAcabados
        Case "FRMSTOCKALMACENPRESALDOS"
            Set GetForm = New frmStockAlmacenPreSaldos
        Case "FRMIMPRIMIRSTOCKSTANTERIAACABADOS"
            Set GetForm = New frmImprimirStockStanteriaAcabados
        Case "FRMEMBSALDOPRENDAS"
            Set GetForm = New frmEmbSaldoPrendas
        Case "FRMPACKINGSTOCK"
            Set GetForm = New frmPackingStock
        Case "FRMSTOCKCONFIRMARRECEPCION"
            Set GetForm = New frmStockConfirmarRecepcion
        Case "FRMSALDOSMUESTRASPROTOS"
            Set GetForm = New frmSaldosMuestrasProtos
        Case "FRMAVANCEDIARIOIFEMPAQ"
            Set GetForm = New frmAvanceDiarioIFEmpaq
        Case "FRMCOMPOSTURAPORLINEA"
            Set GetForm = New frmComposturaPorLinea
        Case "FRMCONSEMISTICKERPRENDA"
            Set GetForm = New frmConsEmiStickerPrenda
        Case "FRMINGRESOCAJAPARAAUDITORIA"
            Set GetForm = New frmIngresoCajaParaAuditoria
        Case "FRMSTKENACABADOSEINSFINAL"
            Set GetForm = New frmSTKenAcabadosEInsFinal
        Case "FRMSEGUNDASVSINSPECCIONFINAL"
            Set GetForm = New frmSegundasVsInspeccionFinal
       
         Case "FRMREGISTROSECTOR"
            Set GetForm = New frmRegistroSector
            
         Case "FRM_INGPREN_RECUSEG"
            Set GetForm = New frm_IngPren_RecuSeg
            
        Case "FRMCAJAPREDESPACHO"
            Set GetForm = New frmCajaPreDespacho
            
        Case "FRMSTOCKCAJAPREDESPACHO"
            Set GetForm = New FrmStockCajaPreDespacho
            
        Case "FRMCAJASREALIZADASPREDESPACHO"
            Set GetForm = New FrmCajasRealizadasPreDespacho
            
        Case "FRMEFICIENCIAPERSONALEMP"
            Set GetForm = New FrmEficienciaPersonalEmp
        
         Case "FRMINSPECCIONACABADOS"
            Set GetForm = New frmInspeccionAcabados
        
        Case "FRMPROD_SEMANAL_INSPECCION"
            Set GetForm = New FrmProd_Semanal_Inspeccion
            
        Case "FRMINSPECCIONACABADOSREPROCESOS"
            Set GetForm = New frmInspeccionAcabadosReprocesos
        
        Case "FRMPROD_SEMANAL_INSPECCION_REPROCESOS"
            Set GetForm = New FrmProd_Semanal_Inspeccion_Reprocesos
        
        Case "FRMEFICI_INCENTIVO_INSPECC"
            Set GetForm = New FrmEfici_Incentivo_Inspecc
            
        Case "FRMEFICI_INCENTIVO_INSPECC_REPROCESOS"
            Set GetForm = New FrmEfici_Incentivo_Inspecc_reprocesos
            
        Case "FRMPRODUCCION_INSPECCION_CALIDAD"
            Set GetForm = New FrmProduccion_Inspeccion_Calidad
            
        Case "FRMPRODUCCION_INSPECCION_REPROCESOS_CALIDAD"
            Set GetForm = New FrmProduccion_Inspeccion_Reprocesos_Calidad
        Case "FRMMANTE_TIPOINSPE"
            Set GetForm = New FrmMante_TipoInspe
            
        Case "FRMTRANSFERACABADOS"
            Set GetForm = New frmTransferAcabados
            
        Case "FRMTRANSFERACABADOS_REPRO"
            Set GetForm = New FrmTransferAcabados_Repro
            
        Case "FRMPRODUCCION_TRANSFER_CALIDAD"
            Set GetForm = New FrmProduccion_Transfer_Calidad
            
        Case "FRMPRODUCCION_TRANSFER_REPROCESOS_CALIDAD"
            Set GetForm = New FrmProduccion_Transfer_Reprocesos_Calidad
            
        Case "FRMEFICI_INCENTIVO_TRANSFER"
            Set GetForm = New FrmEfici_Incentivo_Transfer
        
        Case "FRM_REPAVANCEENCAJADOXLINEA"
            Set GetForm = New Frm_RepAvanceEncajadoxLinea
            
        Case "FRMRPTCONTROLAVANCEENCAJADO"
            Set GetForm = New frmRptControlAvanceEncajado
            
        Case "FRM_REPPRODUCCIONDIARIAACABADO"
            Set GetForm = New Frm_RepProduccionDiariaAcabado
            
        Case "FRMMANTINCIDENCIAACABADO"
            Set GetForm = New frmMantIncidenciaAcabado
            
        Case "FRMREPORTEINCIDENCIASACABADOS"
            Set GetForm = New frmReporteIncidenciasAcabados
            
    End Select
End Function


Public Function OpenForm(ByVal strFormName As String, ByVal lngParentHwnd As Long) As Long

    Dim objForm As Form
    
    On Error GoTo eH

    'We don't want to allow creating multiple instances of the same form
    'so we return the existing form handle if it is in the Forms collection

    'Set objForm = GetFormVB6(strFormName)
    Set objForm = GetForm(strFormName)

    If objForm Is Nothing Then
                
        'Creates a new instance of the form
        Set objForm = VB.Forms.Add(strFormName)
        OpenForm = objForm.hwnd
    
    Else
    
        'If it is already open then return the handle
        OpenForm = objForm.hwnd
    
    End If
    
    Exit Function
    
eH:

    Err.Clear
    OpenForm = 0 'Return Error
    
End Function

Public Function GetWindowBorderStyle(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowBorderStyle = -1
    Else
        GetWindowBorderStyle = objForm.BorderStyle
    End If

End Function

Public Sub SetWindowBorderStyle(ByVal lngHandle As Long, ByVal lngBorderStyle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If Not objForm Is Nothing Then
        ChangeFormBorder objForm, lngBorderStyle
    End If
 
End Sub

Public Function GetWindowTitle(ByVal lngHandle As Long) As String

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowTitle = ""
    Else
        GetWindowTitle = objForm.Caption
    End If

End Function

Public Function GetWindowWidth(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowWidth = 0
    Else
        GetWindowWidth = objForm.ScaleX(objForm.ScaleWidth, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowHeight(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowHeight = 0
    Else
        GetWindowHeight = objForm.ScaleX(objForm.ScaleHeight, vbTwips, vbPixels)
    End If

End Function

Public Function GetWindowState(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetWindowState = 0
    Else
        GetWindowState = objForm.WindowState
    End If
    
End Function

Public Function GetStartUpPosition(ByVal lngHandle As Long) As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then
        GetStartUpPosition = 0
    Else
        GetStartUpPosition = objForm.StartUpPosition
    End If

End Function

Public Function ResizeForm(ByVal lngHandle As Long, ByVal lngAncho As Long, ByVal lngAlto As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

    If objForm Is Nothing Then Exit Function

    On Error Resume Next
    
    objForm.Move 0, 0, objForm.ScaleX(lngAncho, vbPixels, vbTwips), objForm.ScaleY(lngAlto, vbPixels, vbTwips)

End Function

Public Function IsFormOpen(ByVal lngHandle As Long) As Boolean

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then
        IsFormOpen = False
    Else
        IsFormOpen = True
    End If

End Function

Public Function OpenFormCount() As Long

    OpenFormCount = VB.Forms.Count

End Function

Public Sub CloseForm(ByVal lngHandle As Long)

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)
    
    If objForm Is Nothing Then Exit Sub
    
    Dim oform As Form
    Set oform = GetFormVB6("Frm_Toolbar")
    
    If Not oform Is Nothing Then
        Unload oform
    End If
    
    Unload objForm
    
    

End Sub

Public Function GetMessage(ByVal lngHandle As Long, ByRef strParameters As String) As String

    strParameters = gstrParameters
    GetMessage = gstrMessage

End Function

Public Sub DeleteMessage()

    gstrMessage = ""
    gstrParameters = ""

End Sub


'------------------------------------------------------------------------------
' Métodos privados
'------------------------------------------------------------------------------

Private Function GetFormVB6(ByVal strFormName As String) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.Name = strFormName Then
            Set GetFormVB6 = objForm
            Exit Function
        End If
    Next
    
    Set GetFormVB6 = Nothing

End Function

Private Function GetFormByHandle(ByVal lngHandle As Long) As Form

    Dim objForm As Form

    For Each objForm In VB.Forms
        If objForm.hwnd = lngHandle Then
            Set GetFormByHandle = objForm
            Exit Function
        End If
    Next
    
    Set GetFormByHandle = Nothing

End Function

'Public Function Showform(ByVal sform As String)
'    Main2 GetForm(sform)
'End Function


Public Sub PrintPreview(ByVal strFormName As String)
    Dim frm As Form
    Dim oGrx As GridEx
    Dim oControl As Control
    
    Set frm = GetFormVB6(strFormName)
    
    For Each oControl In frm.Controls
        If TypeOf oControl Is GridEX20.GridEx Then
            With oControl.PrinterProperties
                .RepeatHeaders = True
                .TranslateColors = True
                '.FooterString(jgexHFLeft) = Now
                'Right footer is set in the BeforePrintPage to indicate page number
            End With
            Load frmPreview
            frmPreview.Move frm.Left, frm.Top, frm.width, frm.height
            oControl.PrintPreview frmPreview.grPrev, False
            frmPreview.Show 1
            Set frmPreview = Nothing
            Exit For
        End If
    Next
    
End Sub


Public Sub GetControlFocus(ByVal lngHandle As Long)
On Error GoTo ERRX
    Dim Success As Long
    Dim SavedWnd As Long
    Dim moveLines As Long

    Dim objForm As Form
    Set objForm = GetFormByHandle(lngHandle)

         
    'save the window handle of the control that currently has focus
    'If Not objForm.ActiveControl Is Nothing Then
       SavedWnd = objForm.ActiveControl.hwnd
    'End If
       
    'Restore the focus to the original control
    Call PutFocus(lngHandle)
    'If Not objForm.ActiveControl Is Nothing Then
        Call PutFocus(SavedWnd)
    'End If
ERRX:
    'err.Raise 12555, "Configuración", "Configurando Ventana"
    MsgBox "Configurando Ventana", vbInformation, "Configuración"
    'MsgBox ""
End Sub


Public Property Get AnoPeriodoContableVigente() As String
    AnoPeriodoContableVigente = sAnoPeriodoContableVigente
End Property

Public Property Let AnoPeriodoContableVigente(ByVal vNewValue As String)
    sAnoPeriodoContableVigente = vNewValue
    sAnoContableVigente = Mid(sAnoPeriodoContableVigente, 1, 4)
    sPeriodoContableVigente = Mid(sAnoPeriodoContableVigente, 5, 2)
End Property


