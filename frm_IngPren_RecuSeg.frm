VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frm_IngPren_RecuSeg 
   Caption         =   "Ingreso de Prendas a Recuperado Segundas"
   ClientHeight    =   6060
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   10530
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Fra_Det 
      Caption         =   "Imprimir Detalle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   3000
      TabIndex        =   19
      Top             =   2160
      Visible         =   0   'False
      Width           =   3255
      Begin VB.OptionButton OptSegundas 
         Caption         =   "Segundas"
         Height          =   255
         Left            =   360
         TabIndex        =   22
         Top             =   1200
         Width           =   1095
      End
      Begin VB.OptionButton OptSalida 
         Caption         =   "Salida"
         Height          =   255
         Left            =   360
         TabIndex        =   21
         Top             =   840
         Width           =   1095
      End
      Begin VB.OptionButton OptIngreso 
         Caption         =   "Ingreso"
         Height          =   255
         Left            =   360
         TabIndex        =   20
         Top             =   480
         Value           =   -1  'True
         Width           =   1095
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   420
         Left            =   360
         TabIndex        =   23
         Top             =   1560
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~4~~0~True~False~&Imprimir~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1815
      Left            =   3480
      TabIndex        =   12
      Top             =   2400
      Visible         =   0   'False
      Width           =   2895
      Begin MSComCtl2.DTPicker DTPicker3 
         Height          =   285
         Left            =   1080
         TabIndex        =   17
         Top             =   885
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         Format          =   19005441
         CurrentDate     =   40826
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   285
         Left            =   1080
         TabIndex        =   15
         Top             =   555
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   503
         _Version        =   393216
         Format          =   19005441
         CurrentDate     =   40826
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   420
         Left            =   240
         TabIndex        =   13
         Top             =   1260
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~4~~0~True~False~&Imprimir~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Rango de Fechas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   18
         Top             =   165
         Width           =   2655
      End
      Begin VB.Label Label3 
         Caption         =   "Hasta"
         Height          =   255
         Left            =   480
         TabIndex        =   16
         Top             =   945
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Desde"
         Height          =   255
         Left            =   480
         TabIndex        =   14
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   3240
      TabIndex        =   8
      Top             =   2760
      Visible         =   0   'False
      Width           =   3375
      Begin VB.TextBox txtPrendas 
         Height          =   300
         Left            =   1320
         TabIndex        =   10
         Top             =   300
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   420
         Left            =   600
         TabIndex        =   11
         Top             =   720
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~4~~0~True~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Prendas"
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   7320
      TabIndex        =   3
      Top             =   480
      Width           =   1095
   End
   Begin VB.TextBox txtDesOP 
      Height          =   320
      Left            =   2640
      TabIndex        =   2
      Top             =   600
      Width           =   3615
   End
   Begin VB.OptionButton optOP 
      Caption         =   "OP"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   7
      Top             =   600
      Width           =   855
   End
   Begin VB.OptionButton optFecha 
      Caption         =   "Fecha"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   240
      Value           =   -1  'True
      Width           =   975
   End
   Begin VB.TextBox txtCodOP 
      Height          =   320
      Left            =   1320
      TabIndex        =   1
      Top             =   600
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Left            =   1320
      TabIndex        =   0
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   19005441
      CurrentDate     =   40812
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4140
      Left            =   0
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1080
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   7303
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frm_IngPren_RecuSeg.frx":0000
      Column(2)       =   "frm_IngPren_RecuSeg.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frm_IngPren_RecuSeg.frx":016C
      FormatStyle(2)  =   "frm_IngPren_RecuSeg.frx":02A4
      FormatStyle(3)  =   "frm_IngPren_RecuSeg.frx":0354
      FormatStyle(4)  =   "frm_IngPren_RecuSeg.frx":0408
      FormatStyle(5)  =   "frm_IngPren_RecuSeg.frx":04E0
      FormatStyle(6)  =   "frm_IngPren_RecuSeg.frx":0598
      FormatStyle(7)  =   "frm_IngPren_RecuSeg.frx":0678
      FormatStyle(8)  =   "frm_IngPren_RecuSeg.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frm_IngPren_RecuSeg.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   120
      TabIndex        =   5
      Top             =   5400
      Width           =   10260
      _ExtentX        =   18098
      _ExtentY        =   926
      Custom          =   $"frm_IngPren_RecuSeg.frx":09AC
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frm_IngPren_RecuSeg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String

Dim Fecha As String
Dim secuencia As String
Dim tipmov As String
Dim op As String
Dim motivo As String
Dim Present As String

Private Sub Command1_Click()
    Call Buscar
End Sub

Sub Buscar()
On Error GoTo Err_Buscar
i = GridEX1.Row
strSQL = "EXEC CF_SM_MUESTRA_RECUPERACION_SEGUNDAS_MOVS '" & IIf(optFecha(0).Value = True, 1, 2) & "','" & DTPicker1.Value & "','" & Trim(txtCodOP.Text) & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.Columns("Nom_Cliente").Width = 1800
'GridEX1.Columns("cod_fabrica").Width = 1000
'GridEX1.Columns("op").Width = 1000
'GridEX1.Columns("estilo_cliente").Width = 1500
'GridEX1.Columns("sector").Width = 1000
'GridEX1.Columns("cod_modulo").Width = 900
'GridEX1.Columns("num_prendas").Width = 1200
'GridEX1.Columns("operacion").Width = 800
     GridEX1.Row = i
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Private Sub Command2_Click()
    Frame1.Visible = False
End Sub

Private Sub Form_Load()
On Error GoTo Err_Buscar
    DTPicker1.Value = Date
    FunctButt1.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Fecha"
End Sub

Private Sub Frame3_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
   Select Case UCase(Trim(ActionName))
        Case "ADICIONAR": Call Adicionar
                          If Trim(frm_IngPren_RecuSeg_Adicionar.Fecha) <> "" Then
                            DTPicker1.Value = frm_IngPren_RecuSeg_Adicionar.Fecha
                          End If
                          Call Buscar
                         
        Case "MODIFICAR": Call Modificar
        Case "ELIMINAR": i = GridEX1.Row
                         Call ELIMINAR
                         Call Buscar
                         Frame1.Visible = False
                         GridEX1.Row = i
        Case "IMPRIMIR": Reporte
        Case "STOCK":
                        If GridEX1.RowCount > 0 Then
                            frm_IngPren_RecuSeg_Stock.V_Fabrica = "001"
                            frm_IngPren_RecuSeg_Stock.V_Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
                            frm_IngPren_RecuSeg_Stock.V_OP = Trim(GridEX1.Value(GridEX1.Columns("op").Index))
                            frm_IngPren_RecuSeg_Stock.V_Talla = Trim(GridEX1.Value(GridEX1.Columns("talla").Index))
                            frm_IngPren_RecuSeg_Stock.Show 1
                        End If
        Case "SEGUNDAS"
             If GridEX1.RowCount > 0 Then
                FrmVerSegundas.Sop = txtCodOP.Text
                FrmVerSegundas.Sfabrica = "001"
                FrmVerSegundas.CARGAR
                FrmVerSegundas.Show 1
             End If
        Case "ESTADISTICA":
                DTPicker2.Value = Date
                DTPicker3.Value = Date
                Frame2.Visible = True
        Case "IMPRIMIRDET"
            Fra_Det.Visible = True
        Case "SALIR": Unload Me
    End Select
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    
    'strSQL = "cf_muestra_pendientes_kgs_lavado_pano"

    'Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
'    If oRs.RecordCount = 0 Then
'        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
'        Exit Sub
'    End If
'
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptPrendasRecupSegundas.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, GridEX1.ADORecordset
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Sub Adicionar()
    frm_IngPren_RecuSeg_Adicionar.Show 1
End Sub

Sub Modificar()

    If GridEX1.RowCount > 0 Then
    Frame1.Visible = True
        Fecha = Trim(GridEX1.Value(GridEX1.Columns("fecha").Index))
        secuencia = Trim(GridEX1.Value(GridEX1.Columns("secuencia").Index))
        tipmov = Trim(GridEX1.Value(GridEX1.Columns("TipMov").Index))
        op = Trim(GridEX1.Value(GridEX1.Columns("op").Index))
        motivo = Trim(GridEX1.Value(GridEX1.Columns("motivo").Index))
        txtPrendas.Text = Trim(GridEX1.Value(GridEX1.Columns("prendas").Index))
        Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
    
    
'        frm_IngPren_RecuSeg_Adicionar.DTPicker1 = Trim(GridEX1.Value(GridEX1.Columns("fec_movstk").Index))
'        frm_IngPren_RecuSeg_Adicionar.txtTipMov = Trim(GridEX1.Value(GridEX1.Columns("cod_TipMov").Index))
'        frm_IngPren_RecuSeg_Adicionar.txtCodOP = Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index))
'       'frm_IngPren_RecuSeg_Adicionar.txtPO = Trim(GridEX1.Value(GridEX1.Columns("Fecha").Index))
'        frm_IngPren_RecuSeg_Adicionar.txtCodMotivo = Trim(GridEX1.Value(GridEX1.Columns("cod_motivo").Index))
'
'        frm_IngPren_RecuSeg_Adicionar.BuscaTipMov (1)
'        frm_IngPren_RecuSeg_Adicionar.BuscaOP
'        frm_IngPren_RecuSeg_Adicionar.BuscaMotivo (1)
'
'        frm_IngPren_RecuSeg_Adicionar.DTPicker1.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtTipMov.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtTipMovDes.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtCodOP.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtCliente.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtPO.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtCodMotivo.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.txtDesMotivo.Enabled = False
'        frm_IngPren_RecuSeg_Adicionar.Show 1
    Else
        MsgBox "No hay registros para modificar", vbInformation
    End If
End Sub

Sub ELIMINAR()
    If GridEX1.RowCount > 0 Then
        If (MsgBox("¿Esta seguro que desea eliminar el registro?", vbYesNo, "Eliminar")) = vbYes Then
            strSQL = "EXEC CF_UP_MAN_Recuperacion_Segundas_Movs 'D','" & Trim(GridEX1.Value(GridEX1.Columns("Fecha").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index)) & "','','','','','',''"
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Registro eliminado", vbInformation
        End If
    Else
        MsgBox "No hay registros para Eliminar", vbInformation
    End If
       
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "GRABAR": i = GridEX1.Row
                            Call Grabar
                            Call Buscar
                            GridEX1.Row = i
                            Frame1.Visible = False
        Case "CANCELAR": Frame1.Visible = False
    End Select
End Sub

Sub Grabar()
On Error GoTo Err_Buscar
        strSQL = "EXEC CF_UP_MAN_Recuperacion_Segundas_Movs 'U','" & Fecha & "','" & secuencia & "','" & tipmov & "','" & op & "','" & Present & "','" & Talla & "','" & motivo & "','" & txtPrendas.Text & "'"
        ExecuteSQL cCONNECT, strSQL
        MsgBox "Registro Modificado", vbInformation
        
'        @fec_movstk as datetime,
'@secuencia as int,
'@cod_tipmov as char(3),
'@cod_ordpro as cod_ordpro,
'@cod_present as int,
'@cod_talla as cod_talla,
'@cod_motivo as char(5),
'@num_prendas as int
        
        
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "IMPRIMIR":   Call Estadistica
                           Frame2.Visible = False
        Case "CANCELAR": Frame2.Visible = False
    End Select

End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte_Detalle
        Case "CANCELAR"
            Fra_Det.Visible = False
    End Select
End Sub

Private Sub Reporte_Detalle()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim ClaMov As String
    
    If OptIngreso.Value = True Then
        ClaMov = "E"
    ElseIf OptSalida.Value = True Then
        ClaMov = "S"
    Else
        ClaMov = "2"
    End If
    
    strSQL = "CF_MUESTRA_DETALLE_RECUPERACION_SEGUNDAS_DIA '" & Trim(DTPicker1.Value) & "','" & Trim(ClaMov) & "'"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptMuestra_Detalle_Rec_2da.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub txtCodOP_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Trim(txtCodOP.Text) <> "" Then
        txtCodOP.Text = Right("00000" & txtCodOP.Text, 5)
        strSQL = "select dbo.cf_Devuelve_Des_EstPro('001','" & txtCodOP.Text & "')"
        txtDesOP.Text = DevuelveCampo(strSQL, cCONNECT)
        SendKeys "{TAB}"
    End If
End If
End Sub

Private Sub Estadistica()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim fecini As String
    Dim fecfin As String
    
    fecini = DTPicker2.Value
    fecfin = DTPicker3.Value
    
    strSQL = "cf_estadisticas_Recuperacion_Segundas_Movs '" & fecini & "','" & fecfin & "'"

    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión...", vbExclamation
        Exit Sub
    End If

    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptEstadisticaRecuperacionSegunda.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, fecini, fecfin
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
