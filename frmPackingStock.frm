VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmPackingStock 
   Caption         =   "Stock Packing en APT Prendas Exportación"
   ClientHeight    =   5760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   5760
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame fraClienteTemporada 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox CmbAlmacen 
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5040
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   480
         Width           =   5115
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1080
         TabIndex        =   2
         Tag             =   "..."
         Top             =   480
         Width           =   300
      End
      Begin VB.TextBox TxtAbr_Cliente 
         Height          =   285
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   825
      End
      Begin VB.TextBox TxtNom_Cliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1440
         TabIndex        =   3
         Top             =   480
         Width           =   3360
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10200
         TabIndex        =   5
         Top             =   300
         Width           =   1320
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Almacen"
         Height          =   195
         Left            =   5040
         TabIndex        =   9
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   480
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3960
      Left            =   120
      TabIndex        =   8
      Top             =   1080
      Width           =   11685
      _ExtentX        =   20611
      _ExtentY        =   6985
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmPackingStock.frx":0000
      Column(2)       =   "frmPackingStock.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmPackingStock.frx":016C
      FormatStyle(2)  =   "frmPackingStock.frx":02A4
      FormatStyle(3)  =   "frmPackingStock.frx":0354
      FormatStyle(4)  =   "frmPackingStock.frx":0408
      FormatStyle(5)  =   "frmPackingStock.frx":04E0
      FormatStyle(6)  =   "frmPackingStock.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmPackingStock.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   3045
      TabIndex        =   6
      Top             =   5160
      Width           =   4995
      _ExtentX        =   8811
      _ExtentY        =   900
      Custom          =   $"frmPackingStock.frx":0850
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9240
      Top             =   5040
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmPackingStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim STRsql As String
Dim opcion As String
Dim codigoFa As String
Dim Proceso As String
Dim stCod_Cliente As String
Dim sCod_Fabrica As String
Dim nivelAgrupamiento As String
Dim sCod_Almacen As String

Public SCADENA As String
Public num As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String



Public Sub Buscar()
On Error GoTo Err_Buscar
Select Case sCod_Almacen
    Case "62"
        STRsql = "EXEC CF_MUESTRA_PRENDAS_APT_EXPORTACION_POR_DESPACHAR_test '" & TxtAbr_Cliente.Text & "'"
    Case "93"
        STRsql = "EXEC CF_MUESTRA_PRENDAS_APTL_EXPORTACION_POR_DESPACHAR_test  '" & TxtAbr_Cliente.Text & "'"
    Case "94"
        STRsql = "EXEC CF_MUESTRA_PRENDAS_APTI_EXPORTACION_POR_DESPACHAR_test  '" & TxtAbr_Cliente.Text & "'"
    Case Else
        Exit Sub
End Select
'STRsql = "EXEC CF_MUESTRA_PRENDAS_APT_EXPORTACION_POR_DESPACHAR '" & TxtAbr_Cliente.Text & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRsql, cCONNECT)
GridEX1.FrozenColumns = 4
GridEX1.ColumnHeaderHeight = 500


GridEX1.Columns("Flg").ColumnType = jgexCheckBox
GridEX1.Columns("Flg").Visible = True
GridEX1.Columns("Flg").EditType = jgexEditCheckBox
GridEX1.Columns("Flg").width = 400


GridEX1.Columns("Nom_Cliente").Caption = "Cliente"
GridEX1.Columns("Nom_Cliente").width = 1200
GridEX1.Columns("Nom_Cliente").EditType = jgexEditNone

GridEX1.Columns("Num_Packing").Caption = "Nº Packing"
GridEX1.Columns("Num_Packing").width = 800
GridEX1.Columns("Num_Packing").EditType = jgexEditNone

GridEX1.Columns("PO").Caption = "PO"
GridEX1.Columns("PO").width = 1000
GridEX1.Columns("PO").EditType = jgexEditNone

GridEX1.Columns("Lote").Caption = "Lote"
GridEX1.Columns("Lote").width = 800
GridEX1.Columns("Lote").EditType = jgexEditNone

GridEX1.Columns("Estilo_Cliente").Caption = "Estilo Cliente"
GridEX1.Columns("Estilo_Cliente").width = 800
GridEX1.Columns("Estilo_Cliente").EditType = jgexEditNone

GridEX1.Columns("Nombre_Estilo").Caption = "Nombre Estilo"
GridEX1.Columns("Nombre_Estilo").width = 1200
GridEX1.Columns("Nombre_Estilo").EditType = jgexEditNone

'GridEX1.Columns("Por_Confirmar").Caption = "Por Confirmar"
'GridEX1.Columns("Por_Confirmar").width = 800
'GridEX1.Columns("Por_Confirmar").EditType = jgexEditNone

GridEX1.Columns("En_Almacen").Caption = "En Almacen"
GridEX1.Columns("En_Almacen").width = 800
GridEX1.Columns("En_Almacen").EditType = jgexEditNone

'GridEX1.Columns("Total").Caption = "Total"
'GridEX1.Columns("Total").width = 800
'GridEX1.Columns("Total").EditType = jgexEditNone

GridEX1.Columns("Saldo_por_Despachar").Caption = "Saldo por Despachar"
GridEX1.Columns("Saldo_por_Despachar").width = 1000
GridEX1.Columns("Saldo_por_Despachar").EditType = jgexEditNone
  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Inventario Saldos"
End Sub

Private Sub CmbAlmacen_Click()
sCod_Almacen = Mid(CmbAlmacen.Text, 1, 2)
End Sub

Private Sub cmdBusCliente_Click()

End Sub

Private Sub Form_Load()
GetLocation Me
CenterForm Me
'ResizeForm Me
CARGA_COMBOS
End Sub

Private Sub Form_Resize()
ResizeControls Me

End Sub

Sub CARGA_COMBOS()
    Dim STRsql As String
'    strSQL = "SM_MUESTRA_CF_ALMACEN   '$' "
'    strSQL = VBsprintf(strSQL, vusu)
'    Call LlenaCombo(Me.CmbAlmacen, strSQL, cCONNECT)
    
    STRsql = "EXEC SM_MUESTRA_CF_ALMACEN_APT_PACKING '" & vusu & "'"
    LlenaCombo CmbAlmacen, STRsql, cCONNECT
    
End Sub
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Buscar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName

Case "IMPRIMIR"
If GridEX1.RowCount = 0 Then
     MsgBox "No hay datos en la lista"
Exit Sub
End If
    Reporte
Case "PAQUETES"
SCADENA = ""
Dim i As Integer

If GridEX1.RowCount = 0 Then Exit Sub
            For i = 1 To GridEX1.ADORecordset.RecordCount
                GridEX1.Row = i
                If GridEX1.Value(GridEX1.Columns("Flg").Index) = -1 Then
                    num = ""
                    num = Format((GridEX1.Value(GridEX1.Columns("Num_Packing").Index)), "0000000000")
                    If SCADENA = "" Then
                    SCADENA = num
                    Else
                    SCADENA = SCADENA + "," + num
                    End If
               
                   ' Salvar_Datos ("1")
                End If
            Next
       If SCADENA = "" Then
         MsgBox "Debe seleccionar por lo menos un Packing"
       Else
         Reporte_CONSOLIDADO SCADENA
       End If
       
Case "STOCKALMACEN"

'If GridEX1.RowCount = 0 Then Exit Sub

ImprimirReporte
Case "SALIR"
   Unload Me

End Select
End Sub

Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPakingStock.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset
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
Public Sub Reporte_CONSOLIDADO(SCADENA1 As String)
On Error GoTo hand
Dim SQL As String
Dim oo As Object
Dim Ruta As String
Dim iModo As Integer

iModo = 0

Ruta = vRuta & "\CajasProgramadas_MovimConfec_Aca.xlt"

Set oo = CreateObject("excel.application")
oo.Workbooks.Open Ruta
oo.Visible = True
oo.displayalerts = False


oo.Run "Reporte", "", "", 0, SCADENA1, cCONNECT
Set oo = Nothing

Exit Sub

hand:
ErrorHandler Err, "IMPRESION DE CAJAS PROGRAMADAS"
End Sub
Private Sub TxtAbr_Cliente_Change()
stCod_Cliente = ""
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    
    BUSCACLIENTE 1
End If

End Sub
Private Sub BUSCACLIENTE(opcion As Integer)

Dim rstAux As ADODB.Recordset
    
    STRsql = "SELECT Cod_cliente,Abr_Cliente, Nom_Cliente FROM tg_CLIENTE WHERE "
    
    TxtAbr_Cliente = Trim(TxtAbr_Cliente)
    TxtNom_Cliente = Trim(TxtNom_Cliente)
    Select Case opcion
    Case 1: STRsql = STRsql & "Abr_Cliente like '%" & TxtAbr_Cliente & "%' order by Abr_Cliente"
    Case 2: STRsql = STRsql & "Nom_Cliente like '%" & TxtNom_Cliente & "%' order by Abr_Cliente"
    End Select
    TxtAbr_Cliente = ""
    TxtNom_Cliente = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = STRsql
        .CARGAR_DATOS
        
        .DGridLista.Columns("Cod_cliente").Visible = False
        .DGridLista.Columns("Abr_Cliente").width = 1000
        .DGridLista.Columns("Nom_Cliente").width = 3000
        .Campo = 1

        Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtAbr_Cliente = Trim(rstAux!Abr_Cliente)
            TxtNom_Cliente = Trim(rstAux!Nom_Cliente)
            stCod_Cliente = Trim(rstAux!Cod_Cliente)
           FunctButt1.SetFocus
             Codigo = ""
        End If
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
End Sub





 Public Sub ImprimirReporte()
 On Error GoTo ErrorImpresion
 Dim oo As Object
 
Dim Adors1 As New ADODB.Recordset
Dim rutalogo As String
rutalogo = DevuelveCampo("select ruta_logo=isNUll(ruta_logo,'') from seguridad..seg_empresas where cod_empresa='" & vemp & "'", cCONNECT)

STRsql = " EXEC TG_MUESTRA_STOCKS_EN_ALMACEN_APT_2 "

'strSQL = "TG_MUESTRA_STOCKS_EN_ALMACEN_APT_2 'SAJ'"

Set Adors1 = CargarRecordSetDesconectado(STRsql, cCONNECT)

Set oo = CreateObject("Excel.Application")
    oo.Workbooks.Open vRuta & "\Rpt_Muestra_Stock_APT.XLT"
    oo.Visible = True
    oo.displayalerts = False
    oo.Run "Reporte", Adors1, rutalogo
    
Set oo = Nothing
 

Exit Sub
ErrorImpresion:

   Screen.MousePointer = vbNormal
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub TxtNom_Cliente_Change()

End Sub
