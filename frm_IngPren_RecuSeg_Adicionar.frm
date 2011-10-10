VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_IngPren_RecuSeg_Adicionar 
   Caption         =   "Adicionar"
   ClientHeight    =   5550
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5550
   ScaleWidth      =   7890
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtPO 
      Enabled         =   0   'False
      Height          =   320
      Left            =   5160
      TabIndex        =   16
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtDesMotivo 
      Height          =   320
      Left            =   2160
      TabIndex        =   6
      Top             =   1200
      Width           =   4455
   End
   Begin VB.TextBox txtCodMotivo 
      Height          =   320
      Left            =   1200
      TabIndex        =   5
      Top             =   1200
      Width           =   975
   End
   Begin VB.TextBox txtCliente 
      Enabled         =   0   'False
      Height          =   320
      Left            =   2880
      TabIndex        =   11
      Top             =   840
      Width           =   1815
   End
   Begin VB.TextBox txtCodOP 
      Height          =   320
      Left            =   1200
      TabIndex        =   4
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtTipMovDes 
      Height          =   320
      Left            =   2160
      TabIndex        =   3
      Top             =   480
      Width           =   4455
   End
   Begin VB.TextBox txtTipMov 
      Height          =   320
      Left            =   1200
      TabIndex        =   2
      Top             =   480
      Width           =   975
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Left            =   1200
      TabIndex        =   1
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   19136513
      CurrentDate     =   40812
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2700
      Left            =   0
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2160
      Width           =   7800
      _ExtentX        =   13758
      _ExtentY        =   4763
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
      Column(1)       =   "frm_IngPren_RecuSeg_Adicionar.frx":0000
      Column(2)       =   "frm_IngPren_RecuSeg_Adicionar.frx":00C8
      FmtConditionsCount=   1
      FmtCondition(1) =   "frm_IngPren_RecuSeg_Adicionar.frx":016C
      FormatStylesCount=   8
      FormatStyle(1)  =   "frm_IngPren_RecuSeg_Adicionar.frx":0230
      FormatStyle(2)  =   "frm_IngPren_RecuSeg_Adicionar.frx":0368
      FormatStyle(3)  =   "frm_IngPren_RecuSeg_Adicionar.frx":0418
      FormatStyle(4)  =   "frm_IngPren_RecuSeg_Adicionar.frx":04CC
      FormatStyle(5)  =   "frm_IngPren_RecuSeg_Adicionar.frx":05A4
      FormatStyle(6)  =   "frm_IngPren_RecuSeg_Adicionar.frx":065C
      FormatStyle(7)  =   "frm_IngPren_RecuSeg_Adicionar.frx":073C
      FormatStyle(8)  =   "frm_IngPren_RecuSeg_Adicionar.frx":07E8
      ImageCount      =   0
      PrinterProperties=   "frm_IngPren_RecuSeg_Adicionar.frx":0898
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   2520
      TabIndex        =   9
      Top             =   4920
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   926
      Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~4~~0~True~False~&Grabar~~1~0~SALIR~True~True~&Salir~0~0~3~~0~False~True~&Salir~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   3120
      TabIndex        =   7
      Top             =   1560
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   926
      Custom          =   "0~0~BUSCAR~True~True~&Buscar~0~0~4~~0~True~False~&Buscar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin VB.Label Label6 
      Caption         =   "PO"
      Height          =   255
      Left            =   4800
      TabIndex        =   15
      Top             =   915
      Width           =   375
   End
   Begin VB.Label Label5 
      Caption         =   "Cliente"
      Height          =   255
      Left            =   2280
      TabIndex        =   14
      Top             =   915
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Motivo"
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   1275
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "O/P"
      Height          =   255
      Left            =   360
      TabIndex        =   12
      Top             =   915
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo Mov."
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   585
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Fecha"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   195
      Width           =   975
   End
End
Attribute VB_Name = "frm_IngPren_RecuSeg_Adicionar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String

Public Codigo As String
Public Descripcion As String
Public Fecha As String

Private Sub Form_Load()
On Error GoTo Err_Buscar
    DTPicker1.Value = Date
    Fecha = ""
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Fecha"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case UCase(Trim(ActionName))
                                    
        Case "GRABAR":  Fecha = DTPicker1.Value
                        Call Grabar
                       
        Case "SALIR": Unload Me
    End Select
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
'        GridEX1.Value(GridEX1.Columns(ColIndex).Index) = 99
'    Else
'
'    End If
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

Private Sub txtCodMotivo_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
            Call Me.BuscaMotivo(1)
            FunctButt2.SetFocus
    End If
End Sub

Private Sub txtCodOP_KeyPress(KeyAscii As Integer)
On Error GoTo Err_Buscar
    If KeyAscii = 13 Then
        Call BuscaOP
        txtCodMotivo.SetFocus
    End If
    Call SoloNumeros(Me.txtCodOP, KeyAscii, False, 0, 5)
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Public Sub BuscaOP()
Dim rstAux As ADODB.Recordset
    
        'Txtcod_Fabrica = "001"
        txtCodOP = Trim(txtCodOP)
        txtCodOP = Format(txtCodOP, "00000")
        
        strSQL = "SELECT a.Cod_PurOrd, b.Nom_Cliente " & _
                 "FROM ES_ORDPRO a, TG_CLIENTE b " & _
                 "WHERE a.Cod_Fabrica = '001' " & _
                 "AND   a.Cod_OrdPro = '" & txtCodOP & "' " & _
                 "AND   b.Cod_Cliente = a.Cod_Cliente"
        
        Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If rstAux.RecordCount = 0 Then
            MsgBox "La Orden de Trabajo no Existe", vbCritical, "Orden de Trabajo"
            txtPO = ""
            'lblCod_EstCli = ""
            'lblFecDesp = ""
            txtCliente = ""
            'txtCod_Ordpro.SetFocus
            'SelectionText txtCod_Ordpro
        Else
            rstAux.MoveFirst
            txtPO = rstAux!Cod_PurOrd
            'lblCod_EstCli = rstAux!Cod_EstCli
            txtCliente = rstAux!Nom_Cliente
            'lblFecDesp = Format(rstAux!Fec_DespachoAct, "dd/mm/yyyy")
            
        End If
    
End Sub

Private Sub txtDesMotivo_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
            Call Me.BuscaMotivo(2)
    End If
End Sub

Private Sub txtTipMov_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtTipMov.Text) = "" Then
            Call Me.BuscaTipMov(3)
        Else
            Call Me.BuscaTipMov(1)
        End If
        txtCodOP.SetFocus
    End If
End Sub

Public Sub BuscaTipMov(Opcion As Integer)
On Error GoTo Err_Buscar
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(cod_tipmov) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM cf_tipos_mov_recuperacion WHERE flg_automatico = 'N' AND "
    txtTipMov = Trim(txtTipMov)
    txtTipMovDes = Trim(txtTipMovDes)
    sField = txtTipMov
    Select Case Opcion
    Case 1: strSQL = strSQL & " cod_tipmov   like '%" & Trim(txtTipMov.Text) & "%'  "
    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(txtTipMovDes.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(cod_tipmov) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM cf_tipos_mov_recuperacion WHERE flg_automatico = 'N' "
    End Select
    
    
    txtTipMov = ""
    txtTipMovDes = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("CODIGO").Index)
            Descripcion = .gexList.Value(.gexList.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtTipMov = RTrim(Codigo)
            txtTipMovDes = RTrim(Descripcion)
        End If
        
           
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Private Sub txtTipMovDes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtTipMov.Text) = "" Then
            Call Me.BuscaTipMov(3)
        Else
            Call Me.BuscaTipMov(2)
        End If
    End If
End Sub

Public Sub BuscaMotivo(Opcion As Integer)
On Error GoTo Err_Buscar
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(cod_tipmov) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM cf_tipos_mov_recuperacion WHERE flg_automatico = 'N' AND "
    txtTipMov = Trim(txtTipMov)
    txtTipMovDes = Trim(txtTipMovDes)
    sField = txtTipMov
    Select Case Opcion
'    Case 1: strSQL = strSQL & " cod_tipmov   like '%" & Trim(txtTipMov.Text) & "%'  "
'    Case 2: strSQL = strSQL & " descripcion  like '%" & Trim(txtTipMovDes.Text) & "%' "
'    Case 3: strSQL = " SELECT RTRIM(cod_tipmov) as 'Codigo' , RTRIM(descripcion) AS 'Descripción' FROM cf_tipos_mov_recuperacion WHERE flg_automatico = 'N' "
     Case 1: strSQL = "exec cc_muestra_confec_motivos_validos '%" & Trim(txtCodMotivo.Text) & "%'"
     Case 2: strSQL = "exec cc_muestra_confec_motivos_validos '','%" & Trim(txtDesMotivo.Text) & "%'"
    End Select
    
    
    txtCodMotivo = ""
    txtDesMotivo = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("CODIGO").Index)
            Descripcion = .gexList.Value(.gexList.Columns("DESCRIPCION").Index)
        End If
        
        If Codigo <> "" Then
            txtCodMotivo = RTrim(Codigo)
            txtDesMotivo = RTrim(Descripcion)
        End If
        
            
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Sub Buscar()
On Error GoTo Err_Buscar
    strSQL = "EXEC ES_MUESTRA_MATRIZ_COLOR_TALLA_OP '001','" & Trim(txtCodOP.Text) & "','1'"
                                            
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.Columns("COMBO").Width = 2500
    GridEX1.Columns("cod").Width = 600
    GridEX1.ColumnHeaderFont.Bold = True
    
    For i = 3 To GridEX1.Columns.Count
        GridEX1.Columns(i).Width = 800
        'GridEX1.ColumnHeaders
    Next

Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Sub Grabar()
On Error GoTo Err_Buscar
Dim prendas As Integer
Dim Present As Integer
Dim Talla As String
If (MsgBox("¿Esta seguro?", vbYesNo, "Grabar")) = vbYes Then

    For i = 1 To GridEX1.RowCount
        GridEX1.Row = i
        For Y = 3 To GridEX1.Columns.Count
            If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> "" Then
                If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> 0 Then
                    If Trim(GridEX1.Value(GridEX1.Columns(Y).Index)) <> 99 Then
                        Present = GridEX1.Value(GridEX1.Columns(2).Index)
                        Talla = Mid(GridEX1.Columns(Y).Caption, 4, Len(GridEX1.Columns(Y).Caption) - 3)
                        prendas = GridEX1.Value(GridEX1.Columns(Y).Index)
                        
                        strSQL = "EXEC CF_UP_MAN_Recuperacion_Segundas_Movs 'I','" & DTPicker1.Value & "',0,'" & Trim(txtTipMov) & "','" & Trim(txtCodOP.Text) & "','" & Present & "','" & Talla & "','" & Trim(txtCodMotivo.Text) & "','" & prendas & "'"
                        ExecuteSQL cCONNECT, strSQL
                    End If
                End If
            End If
        Next
    Next
    MsgBox "Datos Guardados Correctamente"
    Unload Me
'Var = gridex1.RowInde(e.RowIndex).Cells(n).Value
End If
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub
