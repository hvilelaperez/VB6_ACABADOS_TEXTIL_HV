VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_Detalle_Saldos_Prendas 
   Caption         =   "Detalle de Prendas Saldos"
   ClientHeight    =   5340
   ClientLeft      =   60
   ClientTop       =   348
   ClientWidth     =   9432
   LinkTopic       =   "Form1"
   ScaleHeight     =   5340
   ScaleWidth      =   9432
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      Begin GridEX20.GridEX GridEX1 
         Height          =   4335
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Width           =   9015
         _ExtentX        =   15896
         _ExtentY        =   7641
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   288
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "Frm_Detalle_Saldos_Prendas.frx":0000
         Column(2)       =   "Frm_Detalle_Saldos_Prendas.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "Frm_Detalle_Saldos_Prendas.frx":016C
         FormatStyle(2)  =   "Frm_Detalle_Saldos_Prendas.frx":02A4
         FormatStyle(3)  =   "Frm_Detalle_Saldos_Prendas.frx":0354
         FormatStyle(4)  =   "Frm_Detalle_Saldos_Prendas.frx":0408
         FormatStyle(5)  =   "Frm_Detalle_Saldos_Prendas.frx":04E0
         FormatStyle(6)  =   "Frm_Detalle_Saldos_Prendas.frx":0598
         ImageCount      =   0
         PrinterProperties=   "Frm_Detalle_Saldos_Prendas.frx":0678
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2850
      TabIndex        =   2
      Top             =   4680
      Width           =   3735
      _ExtentX        =   6583
      _ExtentY        =   910
      Custom          =   $"Frm_Detalle_Saldos_Prendas.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_Detalle_Saldos_Prendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public stipo_trabajador As String
Public sCod_trabajador  As String
Public ssec             As String
Public Snombres         As String
Public stipo As String
Public sempresa As String
Public scod_fabrica  As String
Public sano  As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
Dim ContaFilas_Boleta As Integer, vcod_Trabajador As String
Dim ContaFilas_Resumen As Integer
Public scorre_cliente  As String



Private Sub Form_Load()

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ADICIONAR"
        
        frmAdiccionaPrendasSaldos.scorrecliente = scorre_cliente
        frmAdiccionaPrendasSaldos.scorprendas = GridEX1.Value(GridEX1.Columns("correlativo_items").Index)
        frmAdiccionaPrendasSaldos.snumprendas = GridEX1.Value(GridEX1.Columns("num_prendas").Index)
        frmAdiccionaPrendasSaldos.MOSTRAR
        frmAdiccionaPrendasSaldos.Show 1
Case "IMPRIMIR"
    Reporte

Case "SALIR"
    Unload Me

End Select
End Sub

Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptSaldosPrendas.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", scorre_cliente, cCONNECT
    oo.Visible = True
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


Sub MOSTRAR()
Dim strSQL As String
On Error GoTo Fin


strSQL = "SM_MUESTRA_tg_embarque_saldos_detalle '" & scorre_cliente & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.Columns("COD_CLIENTE").Width = 800
GridEX1.Columns("COD_CLIENTE").Caption = "Cliente"
GridEX1.Columns("COD_CLIENTE").HeaderAlignment = jgexAlignCenter


GridEX1.Columns("COD_TEMCLI").Width = 1000
GridEX1.Columns("COD_TEMCLI").Caption = "Temporada"
GridEX1.Columns("COD_TEMCLI").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("COD_ESTCLI").Width = 1000
GridEX1.Columns("COD_ESTCLI").Caption = "Estilo"
GridEX1.Columns("COD_ESTCLI").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("COD_COLCLI").Width = 1000
GridEX1.Columns("COD_COLCLI").Caption = "Color"
GridEX1.Columns("COD_COLCLI").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("COD_TALLA").Width = 1000
GridEX1.Columns("COD_TALLA").Caption = "Talla"
GridEX1.Columns("COD_TALLA").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("num_prendas").Width = 1000
GridEX1.Columns("num_prendas").Caption = "NºPrendas"
GridEX1.Columns("num_prendas").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("corre_cli").Width = 0
GridEX1.Columns("corre_cli").Caption = "corre_cli"
GridEX1.Columns("corre_cli").HeaderAlignment = jgexAlignCenter

GridEX1.Columns("correlativo_items").Width = 0
GridEX1.Columns("correlativo_items").Caption = "correlativo_items"
GridEX1.Columns("correlativo_items").HeaderAlignment = jgexAlignCenter

Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub ELIMINAR()
On Error GoTo Fin
Dim sTit As String
    
    sTit = "Eliminar La Cuota De Este Trabajador"
    
    If MsgBox("Eliminar Esta Cuota Del Trabajador ", vbQuestion + vbYesNo, sTit) = vbNo Then Exit Sub
    
    strSQL = "EXEC Rh_Up_Prestamo_Personal_Detalle 'D','" & scod_fabrica & "','" & stipo_trabajador & "','" & sCod_trabajador & "','" & ssec & "','" & GridEX1.Value(GridEX1.Columns("Cuota").Index) & "','','','','" & GridEX1.Value(GridEX1.Columns("Monto").Index) & _
    "','',''"
 
    ExecuteSQL cCONNECT, strSQL
    
Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, sTit
End Sub


