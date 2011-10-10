VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTransferAcabados_Repro_Det 
   Caption         =   "Detalle Reprocesos"
   ClientHeight    =   5880
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13125
   LinkTopic       =   "Form1"
   ScaleHeight     =   5880
   ScaleWidth      =   13125
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtCod_operacion_costura 
      Height          =   285
      Left            =   2100
      TabIndex        =   10
      Top             =   1920
      Width           =   1980
   End
   Begin VB.TextBox TxtCod_Variante_operacion 
      Height          =   285
      Left            =   1320
      MaxLength       =   2
      TabIndex        =   9
      Top             =   1920
      Width           =   735
   End
   Begin VB.TextBox txtTipInspeccion 
      Height          =   285
      Left            =   1320
      MaxLength       =   2
      TabIndex        =   7
      Top             =   1560
      Width           =   735
   End
   Begin VB.TextBox txtDesInspeccion 
      Height          =   285
      Left            =   2100
      TabIndex        =   8
      Top             =   1560
      Width           =   5820
   End
   Begin VB.TextBox txtDesTurno 
      Height          =   285
      Left            =   2100
      TabIndex        =   1
      Top             =   480
      Width           =   3660
   End
   Begin VB.TextBox txtCodTurno 
      Height          =   285
      Left            =   1320
      MaxLength       =   1
      TabIndex        =   0
      Top             =   480
      Width           =   735
   End
   Begin VB.TextBox txtPO 
      Height          =   300
      Left            =   6480
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   1200
      Width           =   1455
   End
   Begin VB.TextBox txtNomTrabajador 
      Height          =   300
      Left            =   2760
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   840
      Width           =   5175
   End
   Begin VB.TextBox txtCliente 
      Height          =   300
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   1200
      Width           =   3015
   End
   Begin VB.TextBox txtCodTrabajador 
      Height          =   300
      Left            =   2100
      TabIndex        =   2
      Top             =   840
      Width           =   615
   End
   Begin VB.TextBox txtTipTrabajador 
      Height          =   285
      Left            =   1320
      MaxLength       =   1
      TabIndex        =   17
      Text            =   "O"
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox txtCod_Fabrica 
      Height          =   285
      Left            =   3600
      MaxLength       =   5
      TabIndex        =   16
      Top             =   60
      Width           =   630
   End
   Begin VB.TextBox txtNom_Fabrica 
      Height          =   285
      Left            =   4275
      TabIndex        =   15
      Top             =   60
      Width           =   3660
   End
   Begin VB.CommandButton cmdBuscaFabrica 
      Caption         =   "..."
      Height          =   330
      Left            =   9240
      TabIndex        =   14
      Top             =   5880
      Visible         =   0   'False
      Width           =   330
   End
   Begin VB.TextBox TxtCodOP 
      Height          =   285
      Left            =   1320
      MaxLength       =   5
      TabIndex        =   4
      Top             =   1200
      Width           =   735
   End
   Begin GridEX20.GridEX GridEX2 
      Height          =   2175
      Left            =   8160
      TabIndex        =   18
      Top             =   240
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   3836
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmTransferAcabados_Repro_Det.frx":0000
      Column(2)       =   "FrmTransferAcabados_Repro_Det.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmTransferAcabados_Repro_Det.frx":016C
      FormatStyle(2)  =   "FrmTransferAcabados_Repro_Det.frx":02A4
      FormatStyle(3)  =   "FrmTransferAcabados_Repro_Det.frx":0354
      FormatStyle(4)  =   "FrmTransferAcabados_Repro_Det.frx":0408
      FormatStyle(5)  =   "FrmTransferAcabados_Repro_Det.frx":04E0
      FormatStyle(6)  =   "FrmTransferAcabados_Repro_Det.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmTransferAcabados_Repro_Det.frx":0678
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   1320
      TabIndex        =   19
      Top             =   0
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   59834369
      CurrentDate     =   40966
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   5400
      TabIndex        =   13
      Top             =   5280
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmTransferAcabados_Repro_Det.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   6840
      TabIndex        =   11
      Top             =   1920
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   926
      Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2580
      Left            =   0
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   2520
      Width           =   12960
      _ExtentX        =   22860
      _ExtentY        =   4551
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontBold  =   -1  'True
      HeaderFontWeight=   700
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmTransferAcabados_Repro_Det.frx":08DA
      Column(2)       =   "FrmTransferAcabados_Repro_Det.frx":09A2
      FmtConditionsCount=   1
      FmtCondition(1) =   "FrmTransferAcabados_Repro_Det.frx":0A46
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmTransferAcabados_Repro_Det.frx":0B0A
      FormatStyle(2)  =   "FrmTransferAcabados_Repro_Det.frx":0C42
      FormatStyle(3)  =   "FrmTransferAcabados_Repro_Det.frx":0CF2
      FormatStyle(4)  =   "FrmTransferAcabados_Repro_Det.frx":0DA6
      FormatStyle(5)  =   "FrmTransferAcabados_Repro_Det.frx":0E7E
      FormatStyle(6)  =   "FrmTransferAcabados_Repro_Det.frx":0F36
      FormatStyle(7)  =   "FrmTransferAcabados_Repro_Det.frx":1016
      FormatStyle(8)  =   "FrmTransferAcabados_Repro_Det.frx":10C2
      ImageCount      =   0
      PrinterProperties=   "FrmTransferAcabados_Repro_Det.frx":1172
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      Caption         =   "Tarifado"
      Height          =   195
      Left            =   120
      TabIndex        =   29
      Top             =   1965
      Width           =   585
   End
   Begin VB.Label Label9 
      Caption         =   "Matriz de Presentación / Cantidad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8160
      TabIndex        =   28
      Top             =   0
      Width           =   3255
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Tipo Inspección"
      Height          =   195
      Left            =   120
      TabIndex        =   27
      Top             =   1605
      Width           =   1140
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Turno"
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   525
      Width           =   420
   End
   Begin VB.Label Label6 
      Caption         =   "PO"
      Height          =   255
      Left            =   6120
      TabIndex        =   25
      Top             =   1245
      Width           =   375
   End
   Begin VB.Label Label3 
      Caption         =   "Cliente"
      Height          =   255
      Left            =   2280
      TabIndex        =   24
      Top             =   1245
      Width           =   495
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Fabrica"
      Height          =   195
      Left            =   3000
      TabIndex        =   23
      Top             =   105
      Width           =   525
   End
   Begin VB.Label Label4 
      Caption         =   "Trabajador"
      Height          =   255
      Left            =   120
      TabIndex        =   22
      Top             =   870
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "N/P"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   1245
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Fecha"
      Height          =   255
      Left            =   120
      TabIndex        =   20
      Top             =   105
      Width           =   615
   End
End
Attribute VB_Name = "FrmTransferAcabados_Repro_Det"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Public Fecha As String
Dim ComienzaInsp As Boolean
Dim Cont As Integer

Public sCod_Fabrica As String

Private Sub Form_Load()
On Error GoTo Err_Buscar
    DTPicker1.Value = Date
    Fecha = ""
    
    VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
    
    If txtCod_Fabrica.Enabled = False Then
        'SendKeys "{TAB}"
        'txtCodTurno.SetFocus
    End If
    Call Inicializar
    ComienzaInsp = False
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Fecha"
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_empresa "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT ABr_Fabrica FROM TG_empresa "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_empresa "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
        ssql = "SELECT Cod_Fabrica FROM TG_empresa "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Cod_Fabrica FROM TG_empresa "
        Me.sCod_Fabrica = DevuelveCampo(ssql, cCONNECT)

        'Desopt "A"
        'optOrdProd.Value = True
        
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
                                    
        Case "GRABAR":  Fecha = DTPicker1.Value
                        Call Grabar
                        'obtiene inspeccion
                        Call SumarInspeccion
                        Call Buscar
                       
        Case "SALIR": Unload Me
    End Select
End Sub


Sub Inicializar()
    Cont = 1
    Dim strSQL As String
    Dim rstAux  As ADODB.Recordset
    
    
    
    
    
    
    
    
    
    
    strSQL = "select tip_PROCESO,Des_Tipo_Proceso from TR_Tipo_Inspeccion WHERE tip_PROCESO=" & Cont
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If rstAux.RecordCount > 0 Then
        txtTipInspeccion = Trim(rstAux!Tip_Proceso)
        txtDesInspeccion = Trim(rstAux!Des_Tipo_Proceso)
    End If
End Sub

Sub SumarInspeccion()
    Dim strSQL As String
    Dim rstAux  As ADODB.Recordset
    
    strSQL = "select tip_PROCESO,des_TIPO_PROCESO from TR_Tipo_Inspeccion WHERE tip_PROCESO=" & Cont
    Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    If rstAux.RecordCount > 0 Then
        txtTipInspeccion = Trim(rstAux!Tip_Proceso)
        txtDesInspeccion = Trim(rstAux!Des_Tipo_Proceso)
        'ComienzaInsp = False
    Else
        Call Inicializar
    End If
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case UCase(Trim(ActionName))
        Case "BUSCAR": Call Buscar
    End Select
End Sub



Private Sub GridEX1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
'    Dim nueve As Integer
'    nueve = GridEX1.Value(GridEX1.Columns(ColIndex).Index)
'    If GridEX1.Value(GridEX1.Columns(ColIndex).Index) = "99" Then
'        'MsgBox "No se puede", vbInformation
'        GridEX1.Value(GridEX1.Columns(ColIndex).Index) = 66
'    Else
'
'    End If
'
'    If GridEX1.Columns("cod").Index = 2 Then
'        Cancel = False
'    End If
End Sub


Private Sub GridEX1_GotFocus()
'    GridEx.Bookmark = GridEx.RowBookmark(GridEx.RowIndex(GridEx.Row))

End Sub

Private Sub GridEX1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57
    
    Case 8  'BackSpace
    Case 13
        'FunctButt1.SetFocus
    Case Else
        KeyAscii = 0
    End Select
    
End Sub

Private Sub GridEX1_KeyUp(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
    Case 13
        If KeyCode = 0 Then
            'MsgBox "dd"
        End If
        FunctButt1.SetFocus
    End Select
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim col As Integer

    If GridEX1.col < 3 Then
        GridEX1.AllowEdit = False
    Else
        GridEX1.AllowEdit = True
    End If
End Sub

Private Sub TxtCod_operacion_costura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Tarifado 2
    End If
End Sub

Private Sub TxtCod_Variante_operacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Buscar_Tarifado 1
    End If
End Sub

Private Sub txtCodOP_KeyPress(KeyAscii As Integer)
On Error GoTo Err_Buscar
    If KeyAscii = 13 Then
        Call BuscaOP
        'FunctButt2.SetFocus
    End If
    Call SoloNumeros(Me.TxtCodOP, KeyAscii, False, 0, 5)
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Sub Buscar()
On Error GoTo Err_Buscar
    strSQL = "EXEC ES_MUESTRA_MATRIZ_COLOR_TALLA_OP '001','" & Trim(TxtCodOP.Text) & "','1'"
                                            
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    LLENAR_MATRIZ_PRENDAS
    
    If GridEX1.RowCount > 0 Then
        GridEX1.Columns("COMBO").Width = 2500
        GridEX1.Columns("cod").Width = 600
        GridEX1.ColumnHeaderFont.Bold = True
        
        For i = 3 To GridEX1.Columns.Count
            GridEX1.Columns(i).Width = 800
        Next
    Else
        Set GridEX1.ADORecordset = Nothing
        txtTipInspeccion.Text = ""
        txtDesInspeccion.Text = ""
        TxtCodOP.SetFocus
        Exit Sub
    End If
        
'        If Cont = 1 Then
'            If ComienzaInsp = False Then
'                GridEX1.SetFocus
'                GridEX1.col = 3
'            Else
'                TxtCodOP.SetFocus
'            End If
'        Else
            GridEX1.SetFocus
            GridEX1.col = 3
       ' End If
    
   
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Private Sub LLENAR_MATRIZ_PRENDAS()
    Dim strSQL As String
    strSQL = "TR_MUESTRA_AVANCE_TRANSFER_REPROCESOS '" & txtCod_Fabrica & "','" & TxtCodOP & "'"
    Set GridEX2.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX2.Columns("COD_PRESENT").Caption = "Cod. Present"
    GridEX2.Columns("DES_PRESENT").Caption = "Des. Present"
    GridEX2.Columns("NUM_PRENDAS").Caption = "Num. Prendas"
    
    GridEX2.Columns("COD_PRESENT").Width = 1100
    GridEX2.Columns("DES_PRESENT").Width = 2200
    GridEX2.Columns("NUM_PRENDAS").Width = 1100
    

End Sub


Sub Grabar()
On Error GoTo Err_Buscar
Dim prendas As Integer
Dim Present As Integer
Dim Talla As String
Dim vSave As Boolean
'If (MsgBox("¿Esta seguro?", vbYesNo, "Grabar")) = vbYes Then

    For i = 1 To GridEX1.RowCount
        GridEX1.Row = i
        For Y = 3 To GridEX1.Columns.Count
            If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> "" Then
                If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> 0 Then
                    If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> 99 Then
                        Present = GridEX1.Value(GridEX1.Columns(2).Index)
                        Talla = Mid(GridEX1.Columns(Y).Caption, 4, Len(GridEX1.Columns(Y).Caption) - 3)
                        prendas = GridEX1.Value(GridEX1.Columns(Y).Index)
                        
                        strSQL = "EXEC TR_UP_MAN_PRODUCCION_TRANSFER_REPROCESOS 'I','" & DTPicker1.Value & "',0,'" & Trim(txtCod_Fabrica.Text) & "','" & Trim(TxtCodOP.Text) & "','" & Present & "','" & Talla & "','" & Trim(txtTipTrabajador.Text) & "','" & Trim(txtCodTrabajador.Text) & "','" & prendas & "','" & Trim(txtCodTurno.Text) & "','" & Trim(txtTipInspeccion.Text) & "','" & TxtCod_operacion_costura.Text & "','" & TxtCod_Variante_operacion.Text & "'"
                        ExecuteSQL cCONNECT, strSQL
                        vSave = True
                    End If
                End If
            End If
        Next
    Next
    'MsgBox "Datos Guardados Correctamente"
    If vSave = True Then
'        TxtCodOP.Text = ""
'        txtCliente.Text = ""
'        txtPO.Text = ""
'        TxtCodOP.SetFocus
        Set GridEX1.ADORecordset = Nothing
        'Var = gridex1.RowInde(e.RowIndex).Cells(n).Value
        Cont = Cont + 1
    Else
        GridEX1.SetFocus
        GridEX1.col = 3
         'MsgBox "Ingrese los datos a guardar"
         Exit Sub
    End If
'End If
ComienzaInsp = True
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
End Sub

Private Sub txtCodTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtTipTrabajador.Text = UCase(txtTipTrabajador.Text)
        If Trim(txtTipTrabajador.Text) = "O" Or Trim(txtTipTrabajador.Text) = "E" Then
            Call BUSCATRABAJADOR(2)
        Else
            MsgBox "Tipo de trabajador debe ser O(Obrero) o E(Empleado) "
        End If
    End If
End Sub

Private Sub txtCodTurno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATURNO(1)
    End If
End Sub

Private Sub txtDesInspeccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_INSPECCION(2)
    End If
End Sub

Private Sub txtDesTurno_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATURNO(2)
    End If
End Sub

Private Sub txtNomTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
    End If
End Sub

Private Sub txtTipInspeccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_INSPECCION(1)
'        GridEX1.SetFocus
'        GridEX1.col = 3
    End If
End Sub

Private Sub txtTipTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtTipTrabajador = UCase(txtTipTrabajador)
        txtCodTrabajador.SetFocus
    End If
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
On Error GoTo Err_Buscar

Dim oTipo As New frmBusqGeneral1
Dim RS As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & txtTipTrabajador.Text & "' and cod_FABRICA = '" & txtCod_Fabrica & "' AND Cod_CenCost='241' AND fec_cese is null"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & txtTipTrabajador.Text & "%' and cod_trabajador like '%" & txtCodTrabajador.Text & "%' and cod_FABRICA = '" & txtCod_Fabrica & "' AND Cod_CenCost='241' AND fec_cese is null"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(txtNomTrabajador.Text) & "%' and cod_FABRICA = '" & txtCod_Fabrica & "' AND Cod_CenCost='241' AND fec_cese is null"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.CARGAR_DATOS

oTipo.DGridLista.Columns("Tipo").Width = 600
oTipo.DGridLista.Columns("Codigo").Width = 1000
oTipo.DGridLista.Columns("nombre").Width = 5000

If oTipo.DGridLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("Tipo").Index)
    Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
    TipoAdd = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    'If Trim(txtTipTrabajador.Text) <> Trim(Codigo) And Trim(txtCodTrabajador.Text) <> Trim(Descripcion) Then
        Call Inicializar
    'End If
    txtTipTrabajador.Text = Codigo
    txtCodTrabajador.Text = Descripcion
    txtNomTrabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
    Me.TxtCodOP.SetFocus
Else
    MsgBox "No existe trabajador."
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
    Me.txtCodTrabajador.SetFocus
End If

Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar Trabajador"
End Sub

Sub BUSCATURNO(Tipo As Integer)
On Error GoTo Err_Buscar

    Dim oTipo As New frmBusqGeneral1
    Dim RS As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select cod_turno as Codigo, des_turno as Descripcion from cf_turno where cod_turno like '%" & txtCodTurno.Text & "%'"
    Else
        oTipo.sQuery = "select cod_turno as Codigo, des_turno as Descripcion from cf_turno where des_turno like '%" & txtDesTurno.Text & "%'"
    End If
    
    oTipo.Caption = "Buscar Turno"
    oTipo.CARGAR_DATOS
    
    oTipo.DGridLista.Columns("Codigo").Width = 600
    oTipo.DGridLista.Columns("Descripcion").Width = 1000
    
    If oTipo.DGridLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
        Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        'If Trim(AntTurno) <> Trim(Codigo) Then
            Call Inicializar
        'End If
        txtCodTurno.Text = Codigo
        txtDesTurno.Text = Descripcion
        
        Codigo = "": Descripcion = "": TipoAdd = ""
        
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
        Me.txtCodTrabajador.SetFocus
    Else
        MsgBox "No existe turno."
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
    End If
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar Turno"
End Sub


Sub BUSCA_INSPECCION(Tipo As Integer)
On Error GoTo Err_Buscar

    Dim oTipo As New frmBusqGeneral1
    Dim RS As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Tip_Proceso as Codigo, Des_Tipo_Proceso as Descripcion from TR_Tipo_Inspeccion where tip_proceso like '%" & txtTipInspeccion.Text & "%'"
    Else
        oTipo.sQuery = "select Tip_Proceso as Codigo, Des_Tipo_Proceso as Descripcion from TR_Tipo_Inspeccion where Des_Tipo_Proceso like '%" & txtDesInspeccion.Text & "%'"
    End If
    
    oTipo.Caption = "Buscar Inspección"
    oTipo.CARGAR_DATOS
    
    oTipo.DGridLista.Columns("Codigo").Width = 600
    oTipo.DGridLista.Columns("Descripcion").Width = 1000
    
    If oTipo.DGridLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
        Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        'If Trim(txtTipInspeccion.Text) <> Trim(Codigo) Then
            Cont = Trim(Codigo)
        'End If
        txtTipInspeccion.Text = Codigo
        txtDesInspeccion.Text = Descripcion
        
        Codigo = "": Descripcion = "": TipoAdd = ""
        
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
        ''''Call Buscar
        
        TxtCod_Variante_operacion.SetFocus
    Else
        MsgBox "No existe inspección."
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
    End If
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar Turno"
End Sub

Public Sub BuscaOP()
On Error GoTo Err_Buscar

Dim rstAux As ADODB.Recordset
    
        'Txtcod_Fabrica = "001"
        TxtCodOP = Trim(TxtCodOP)
        TxtCodOP = Format(TxtCodOP, "00000")
        
        strSQL = "SELECT a.cod_ordpro,a.Cod_PurOrd, b.Nom_Cliente " & _
                 "FROM ES_ORDPRO a, TG_CLIENTE b " & _
                 "WHERE a.Cod_Fabrica = '001' " & _
                 "AND   a.Cod_OrdPro = '" & TxtCodOP & "' " & _
                 "AND   b.Cod_Cliente = a.Cod_Cliente"
        
        Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If rstAux.RecordCount = 0 Then
            MsgBox "La Orden de Trabajo no Existe", vbCritical, "Orden de Trabajo"
            txtPO = ""
            txtCliente = ""
            TxtCodOP.SetFocus
            'SelectionText (TxtCodOP)
            Set GridEX1.ADORecordset = Nothing
        Else
            'If Trim(TxtCodOP.Text) <> Trim(rstAux!cod_ordpro) Then
                Call Inicializar
            'End If
            rstAux.MoveFirst
            txtPO = rstAux!Cod_PurOrd
            txtCliente = rstAux!Nom_Cliente
            txtTipInspeccion.SetFocus
        End If
        
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar OP"
End Sub

Public Sub BUSCA_FABRICA(Tipo As Integer)
On Error GoTo Err_Buscar

    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_empresa WHERE cod_Fabrica = '" & Format(Trim(Me.txtCod_Fabrica.Text), "000") & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_empresa WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_empresa ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        'If Trim(txtCod_Fabrica.Text) <> Trim(Codigo) Then
                            Call Inicializar
                        'End If
                        Me.txtCod_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.txtCodTurno.SetFocus
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar Fabrica"
End Sub




Private Sub Buscar_Tarifado(Opcion As Integer)
On Error GoTo Fin
Dim rstAux As ADODB.Recordset, strSQL As String
    
    
    
    strSQL = "TR_MUESTRA_OPERACIONES '" & sCod_Fabrica & "','" & TxtCodOP.Text & "'"
    
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Me.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
          Codigo = Trim(rstAux!COD_VARIANTE_OPERACION)
          Descripcion = Trim(rstAux!COD_OPERACION_COSTURA)
        ElseIf rstAux.RecordCount = 1 Then
            Codigo = Trim(rstAux!COD_VARIANTE_OPERACION)
            Descripcion = Trim(rstAux!COD_OPERACION_COSTURA)
        Else
          Me.Codigo = ".."
        End If
        
        
        
        
        If Me.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod_Variante_operacion.Text = Trim(Codigo)
            TxtCod_operacion_costura.Text = Trim(Descripcion)
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
            Call Buscar
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly
End Sub
