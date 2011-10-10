VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmProduccionAcabados 
   Caption         =   "Produccion Acabados"
   ClientHeight    =   6240
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9750
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   9750
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraSoloCajas 
      Height          =   1395
      Left            =   4080
      TabIndex        =   10
      Top             =   4230
      Visible         =   0   'False
      Width           =   3045
      Begin VB.CheckBox chkSoloCaja 
         Caption         =   "Retenido por caja incompleta"
         Height          =   285
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Width           =   2535
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   210
         TabIndex        =   12
         Top             =   720
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmProduccionAcabados.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   240
      TabIndex        =   9
      Top             =   5640
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmProduccionAcabados.frx":0097
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9525
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   7920
         TabIndex        =   7
         Top             =   240
         Width           =   1200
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
      Begin VB.CommandButton cmdBuscaOperario 
         Caption         =   "..."
         Height          =   330
         Left            =   4875
         TabIndex        =   5
         Top             =   315
         Width           =   330
      End
      Begin VB.TextBox txtNombre_Modulo 
         Height          =   285
         Left            =   5235
         TabIndex        =   4
         Top             =   315
         Width           =   2010
      End
      Begin VB.TextBox txtCod_Modulo 
         Height          =   285
         Left            =   4020
         TabIndex        =   3
         Top             =   315
         Width           =   840
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   300
         Left            =   720
         TabIndex        =   1
         Top             =   315
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Format          =   89587713
         CurrentDate     =   38775
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Módulo"
         Height          =   195
         Left            =   3480
         TabIndex        =   6
         Top             =   360
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   120
      TabIndex        =   8
      Top             =   1200
      Width           =   9525
      _ExtentX        =   16801
      _ExtentY        =   7435
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmProduccionAcabados.frx":0229
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmProduccionAcabados.frx":057B
      Column(2)       =   "frmProduccionAcabados.frx":0643
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmProduccionAcabados.frx":06E7
      FormatStyle(2)  =   "frmProduccionAcabados.frx":081F
      FormatStyle(3)  =   "frmProduccionAcabados.frx":08CF
      FormatStyle(4)  =   "frmProduccionAcabados.frx":0983
      FormatStyle(5)  =   "frmProduccionAcabados.frx":0A5B
      FormatStyle(6)  =   "frmProduccionAcabados.frx":0B13
      FormatStyle(7)  =   "frmProduccionAcabados.frx":0BF3
      FormatStyle(8)  =   "frmProduccionAcabados.frx":10AB
      ImageCount      =   1
      ImagePicture(1) =   "frmProduccionAcabados.frx":14F7
      PrinterProperties=   "frmProduccionAcabados.frx":1849
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5520
      Top             =   5640
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmProduccionAcabados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim STRsql As String

Public Codigo As String
Public Descripcion As String

Dim vok As Variant



Private Sub cmdBuscaOperario_Click()
        If Trim(Me.txtCod_Modulo.Text) = "" Then
            Call Me.BuscaModulo(3)
        Else
            Call Me.BuscaModulo(1)
        End If
End Sub

Private Sub Form_Load()
Me.DTPicker1 = Date
txtCod_Modulo.TabIndex = 0
FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    Buscar
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim fnuevo As Boolean
Dim numCaja As String

Select Case ActionName
  Case "ADICIONAR"
       
        'Dim frAdCa As New frmAdiccionaCaja
        
'        vok = MsgBox("¿Va realizar peso automatico? ", vbYesNo + vbQuestion, "Confirmación")
'        If vok = vbNo Then
''              Load frmAdiccionaCaja
             frmAdiccionaCaja.sFlg_Captura = "M"
             frmAdiccionaCaja.txtPesoBruto.Enabled = True
             'frmAdiccionaCaja.txtPesoBruto.Visible = False
             frmAdiccionaCaja.Txt_PesoManual.Text = ""
             'frmAdiccionaCaja.Txt_PesoManual.Visible = True
              frmAdiccionaCaja.Txt_PesoManual.Enabled = True
              frmAdiccionaCaja.Txt_PesoManual = Format("00.00")
'
'        Else
'             Load frmAdiccionaCaja
'            frmAdiccionaCaja.sFlg_Captura = "A"
'            frmAdiccionaCaja.txtPesoBruto.Enabled = False
'            frmAdiccionaCaja.txtPesoBruto.Visible = True
'            frmAdiccionaCaja.Txt_PesoManual.Text = ""
'             frmAdiccionaCaja.Txt_PesoManual.Visible = False
'
'        End If
        
        frmAdiccionaCaja.fecRealizacion = Me.DTPicker1.Value
        frmAdiccionaCaja.txtCod_Modulo = Me.txtCod_Modulo
        frmAdiccionaCaja.txtNombre_Modulo = Me.txtNombre_Modulo
        frmAdiccionaCaja.MODULO_EXTERNO
        
        If txtCod_Modulo.Text = "" Then
            MsgBox "DEBE INGRESAR EL MODULO..!!", vbCritical, "Aviso"
            Exit Sub
        End If


        
       
        
        
        frmAdiccionaCaja.Show 1
        'frAdCa.Show 1
        'Set frmAdiccionaCaja = Nothing
'        If frmAdiccionaCaja.codBarra <> "" Then
            Buscar
'            FunctButt2_ActionClick 0, 0, "ADICIONAR"
            'Unload (frAdCa)
'        End If
  Case "MODIFICAR"
        Load frmModificaCaja
        frmModificaCaja.txtCodBarra = GridEX1.Value(GridEX1.Columns("Num_Caja").Index)
        frmModificaCaja.TxtCod_Dimension = GridEX1.Value(GridEX1.Columns("cod_dimensionCaja").Index)
        frmModificaCaja.TxtDes_Dimension = GridEX1.Value(GridEX1.Columns("DES_DIMENSIONCAJA").Index)
        frmModificaCaja.txtPesoBruto = GridEX1.Value(GridEX1.Columns("PesoBrutoCaja").Index)
        frmModificaCaja.txtPesoNeto = GridEX1.Value(GridEX1.Columns("PesoNetoCaja").Index)
        frmModificaCaja.chkRetenidoAcabado.Value = IIf(GridEX1.Value(GridEX1.Columns("Flg_Retenido_por_Avios").Index) = "S", 1, 0)
        frmModificaCaja.Show 1
        numCaja = GridEX1.Value(GridEX1.Columns("Num_Caja").Index)
        Buscar
        fnuevo = GridEX1.Find(GridEX1.Columns("Num_Caja").Index, jgexGreaterThanOrEqualTo, numCaja)
  Case "ELIMINAR"
        If Me.txtCod_Modulo = "" Then MsgBox "Debe elegir un modulo", vbCritical, "Mensaje": Exit Sub
        frmLecturaEliminaCaja.txtCod_Modulo = Me.txtCod_Modulo
        frmLecturaEliminaCaja.txtNombre_Modulo = Me.txtNombre_Modulo
        Load frmLecturaEliminaCaja
        frmLecturaEliminaCaja.Show 1
        
        'If frmEliminaCaja.codBarra <> "" Then
            Buscar
        '    FunctButt2_ActionClick 0, 0, "ELIMINAR"
            'Unload (frAdCa)
        'End If
        
  Case "IMPSTKCAJ"
        fraSoloCajas.Visible = True
  Case "SALIR"
     Unload Me
End Select
End Sub

Sub REPORTE()
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sTitulo As String

On Error GoTo ErrorImpresion
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStocksCajasEnAcabados.XLT"
    
    If chkSoloCaja.Value = 0 Then
        sTitulo = "Cajas Lecturadas Completas"
    Else
        sTitulo = "Cajas Lecturadas Incompletas"
    End If
    
    oo.Visible = True
    oo.Run "REPORTE", CargarRecordSetDesconectado("EXEC cf_acabados_muestra_stocks_cajas_en_acabados " & IIf(chkSoloCaja.Value = 1, "'S'", "'N'"), cCONNECT), sTitulo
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

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "ACEPTAR"
    Call REPORTE
    fraSoloCajas.Visible = False
Case "CANCELAR"
    fraSoloCajas.Visible = False
End Select
End Sub

Private Sub txtCod_modulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Modulo.Text) = "" Then
            Call Me.BuscaModulo(3)
        Else
            Call Me.BuscaModulo(1)
        End If
    End If
End Sub

Private Sub txtNombre_Modulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtNombre_Modulo.Text) = "" Then
        Call Me.BuscaModulo(3)
      Else
         Call Me.BuscaModulo(2)
      End If
    End If
   
End Sub


Public Sub BuscaModulo(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    STRsql = " SELECT RTRIM(Cod_Modulo) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM AC_MODULOS_PRODUCCION WHERE "
    txtCod_Modulo = Trim(txtCod_Modulo)
    txtNombre_Modulo = Trim(txtNombre_Modulo)
    sField = txtCod_Modulo
    Select Case opcion
    Case 1: STRsql = STRsql & " Cod_Modulo   like '%" & Trim(txtCod_Modulo.Text) & "%'  "
    Case 2: STRsql = STRsql & " Descripcion  like '%" & Trim(txtNombre_Modulo.Text) & "%' "
    Case 3: STRsql = " SELECT RTRIM(Cod_Modulo) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM AC_MODULOS_PRODUCCION  "
    End Select
    
    
    txtCod_Modulo = ""
    txtNombre_Modulo = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = STRsql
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
            txtCod_Modulo = RTrim(Codigo)
            txtNombre_Modulo = RTrim(Descripcion)
        End If
        
            FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub Buscar()
On Error GoTo Err_Buscar
    
STRsql = "EXEC AC_SM_PRODUCCION_ACABADOS '1','" & Me.DTPicker1 & "','" & Me.DTPicker1 & "','" & Me.txtCod_Modulo & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRsql, cCONNECT)
GridEX1.FrozenColumns = 4
    
GridEX1.Columns("Num_Caja").Caption = "Nro. Caja"
GridEX1.Columns("Num_Packing").Caption = "#Pack"
GridEX1.Columns("Num_SecPacking").Caption = "N.Sec Pack"

GridEX1.Columns("Num_SecPackColor").Caption = "Sec.PackColor"

GridEX1.Columns("Cod_DimensionCaja").Caption = "Dimension"
GridEX1.Columns("Cod_Cliente").Caption = "Cod. Cliente"
GridEX1.Columns("Cod_PurOrd").Caption = "P/O"
GridEX1.Columns("Cod_LotPurOrd").Caption = "Lote"
GridEX1.Columns("Cod_EstCli").Caption = "Estilo"
GridEX1.Columns("Cod_EstCli").Caption = "Estilo"
GridEX1.Columns("Cod_EstCli").width = 1000
GridEX1.Columns("Fec_Creacion").Caption = "F. Creacion"
GridEX1.Columns("Fec_Creacion").width = 1000
GridEX1.Columns("Fec_Realizacion").Caption = "F. Realiz"
GridEX1.Columns("Fec_Realizacion").width = 1000
GridEX1.Columns("Flg_Status_Caja").Caption = "Estado"
GridEX1.Columns("Flg_Status_Caja").width = 900
GridEX1.Columns("Cod_Sticker").Caption = "Sticker"
GridEX1.Columns("Cod_Sticker").width = 900
GridEX1.Columns("Num_Prendas").Caption = "N. Prendas"
GridEX1.Columns("Num_Prendas").width = 1000
GridEX1.Columns("PesoBrutoCaja").Caption = "P. Bruto"
GridEX1.Columns("PesoBrutoCaja").width = 1000
GridEX1.Columns("PesoNetoCaja").Caption = "P. Neto"
GridEX1.Columns("PesoNetoCaja").width = 1000
GridEX1.Columns("Cod_Sector").Caption = "Sector"
GridEX1.Columns("Cod_Sector").width = 800
GridEX1.Columns("Cod_LinPro").Caption = "Linea"
GridEX1.Columns("Cod_LinPro").width = 900
GridEX1.Columns("Tip_Empaque").Caption = "Tipo.Empaque"
GridEX1.Columns("Tip_Empaque").width = 800
GridEX1.Columns("Cod_Caja_Cliente").Caption = "Cod.Caja Cliente"
GridEX1.Columns("Cod_Caja_Cliente").width = 800
GridEX1.Columns("Fec_DespachoaAlmacen").Caption = "Fec.Despacho Almacen"
GridEX1.Columns("Fec_DespachoaAlmacen").width = 900
GridEX1.Columns("Fec_IngresoaAlmacen").Caption = "Fec.Ingreso Almacen"
GridEX1.Columns("Fec_IngresoaAlmacen").width = 900

  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Inventario Saldos"
End Sub
