VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frm_IngPren_RecuSeg_Stock 
   Caption         =   "Stock en Recuperación Segundas"
   ClientHeight    =   5580
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8325
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5580
   ScaleWidth      =   8325
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4140
      Left            =   120
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   600
      Width           =   8160
      _ExtentX        =   14393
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
      Column(1)       =   "frm_IngPren_RecuSeg_Stock.frx":0000
      Column(2)       =   "frm_IngPren_RecuSeg_Stock.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frm_IngPren_RecuSeg_Stock.frx":016C
      FormatStyle(2)  =   "frm_IngPren_RecuSeg_Stock.frx":02A4
      FormatStyle(3)  =   "frm_IngPren_RecuSeg_Stock.frx":0354
      FormatStyle(4)  =   "frm_IngPren_RecuSeg_Stock.frx":0408
      FormatStyle(5)  =   "frm_IngPren_RecuSeg_Stock.frx":04E0
      FormatStyle(6)  =   "frm_IngPren_RecuSeg_Stock.frx":0598
      FormatStyle(7)  =   "frm_IngPren_RecuSeg_Stock.frx":0678
      FormatStyle(8)  =   "frm_IngPren_RecuSeg_Stock.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frm_IngPren_RecuSeg_Stock.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   3000
      TabIndex        =   1
      Top             =   4920
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   926
      Custom          =   $"frm_IngPren_RecuSeg_Stock.frx":09AC
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Stock en Recuperación Segundas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   600
      TabIndex        =   2
      Top             =   120
      Width           =   7215
   End
End
Attribute VB_Name = "frm_IngPren_RecuSeg_Stock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public V_Fabrica As String
Public V_OP As String
Public V_Present As String
Public V_Talla As String

Private Sub Form_Load()
 Call Buscar
End Sub

Sub Buscar()
On Error GoTo Err_Buscar
strSQL = "EXEC CF_SM_MUESTRA_STOCK_EN_RECUPERACION_SEGUNDAS '','" & V_Fabrica & "','" & V_OP & "','" & V_Present & "','" & V_Talla & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.Columns("Nom_Cliente").Width = 1800
'GridEX1.Columns("cod_fabrica").Width = 1000
'GridEX1.Columns("op").Width = 1000
'GridEX1.Columns("estilo_cliente").Width = 1500
'GridEX1.Columns("sector").Width = 1000
'GridEX1.Columns("cod_modulo").Width = 900
'GridEX1.Columns("num_prendas").Width = 1200
'GridEX1.Columns("operacion").Width = 800
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case UCase(Trim(ActionName))
        Case "IMPRIMIR": Call Imprimir
        
        Case "CANCELAR": Unload Me
    End Select
End Sub

Sub Imprimir()
On Error GoTo ErrorImpresion
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim rutalogo As String


    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockRecuperacionSegundas.XLT"
    rutalogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)
    'strSQL = "EXEC CF_MUESTRA_SEGUNDAS_VS_INGRESOS_INSPECCION_SALDOS '" & sFecINI & "', '" & sFecFIN & "'"
    'Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, rutalogo
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"

End Sub
