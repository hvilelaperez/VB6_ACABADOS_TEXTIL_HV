VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RepAvanceEncajadoxLinea 
   Caption         =   "Reporte Seguimiento Modulos Acabados Encajado"
   ClientHeight    =   6990
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13350
   LinkTopic       =   "Form1"
   ScaleHeight     =   6990
   ScaleWidth      =   13350
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   " Criterios de busqueda"
      Height          =   1515
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   13080
      Begin VB.TextBox TxtGrafico 
         Height          =   285
         Left            =   3490
         MaxLength       =   20
         TabIndex        =   16
         Top             =   1110
         Width           =   1125
      End
      Begin VB.CheckBox ChkDetallado 
         Caption         =   "Mostrar detallado por OP"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   1200
         Width           =   2535
      End
      Begin VB.Frame FrmFechas 
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   375
         Left            =   2760
         TabIndex        =   13
         Top             =   750
         Width           =   6255
         Begin MSComCtl2.DTPicker dtpDesde 
            Height          =   300
            Left            =   1815
            TabIndex        =   2
            Top             =   0
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            Format          =   96010241
            CurrentDate     =   38775
         End
         Begin MSComCtl2.DTPicker dtpHasta 
            Height          =   300
            Left            =   4200
            TabIndex        =   3
            Top             =   0
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   529
            _Version        =   393216
            Format          =   96010241
            CurrentDate     =   38775
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Intervalo de Fechas :                                             hasta"
            Height          =   195
            Left            =   0
            TabIndex        =   14
            Top             =   30
            Width           =   3915
         End
      End
      Begin VB.Frame FrmCliente 
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   2760
         TabIndex        =   10
         Top             =   380
         Width           =   6375
         Begin VB.CommandButton cmdBusCliente 
            Caption         =   "..."
            Height          =   285
            Left            =   1470
            TabIndex        =   11
            Tag             =   "..."
            Top             =   0
            Width           =   300
         End
         Begin VB.TextBox TxtAbr_Cliente 
            Height          =   285
            Left            =   735
            TabIndex        =   0
            Top             =   0
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Cliente 
            Enabled         =   0   'False
            Height          =   285
            Left            =   1815
            TabIndex        =   1
            Top             =   0
            Width           =   3820
         End
         Begin VB.Label Label2 
            Caption         =   "Cliente :"
            Height          =   255
            Left            =   0
            TabIndex        =   12
            Top             =   20
            Width           =   585
         End
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Por Cliente"
         Height          =   300
         Index           =   1
         Left            =   240
         TabIndex        =   9
         Top             =   730
         Width           =   1815
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Por Fecha y Cliente"
         Height          =   300
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10200
         TabIndex        =   4
         Top             =   480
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
      Begin VB.Label Label3 
         Caption         =   "Grafico :"
         Height          =   255
         Left            =   2760
         TabIndex        =   17
         Top             =   1125
         Width           =   585
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4335
      Left            =   120
      TabIndex        =   6
      Top             =   1725
      Width           =   13080
      _ExtentX        =   23072
      _ExtentY        =   7646
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "Frm_RepAvanceEncajadoxLinea.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "Frm_RepAvanceEncajadoxLinea.frx":0352
      Column(2)       =   "Frm_RepAvanceEncajadoxLinea.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "Frm_RepAvanceEncajadoxLinea.frx":04BE
      FormatStyle(2)  =   "Frm_RepAvanceEncajadoxLinea.frx":05F6
      FormatStyle(3)  =   "Frm_RepAvanceEncajadoxLinea.frx":06A6
      FormatStyle(4)  =   "Frm_RepAvanceEncajadoxLinea.frx":075A
      FormatStyle(5)  =   "Frm_RepAvanceEncajadoxLinea.frx":0832
      FormatStyle(6)  =   "Frm_RepAvanceEncajadoxLinea.frx":08EA
      FormatStyle(7)  =   "Frm_RepAvanceEncajadoxLinea.frx":09CA
      FormatStyle(8)  =   "Frm_RepAvanceEncajadoxLinea.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "Frm_RepAvanceEncajadoxLinea.frx":12CE
      PrinterProperties=   "Frm_RepAvanceEncajadoxLinea.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   5880
      TabIndex        =   7
      Top             =   6240
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_RepAvanceEncajadoxLinea.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RepAvanceEncajadoxLinea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim stCod_Cliente As String
Dim STRsql As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd As String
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
            TxtNom_Cliente = Trim(rstAux!NOM_CLIENTE)
            stCod_Cliente = Trim(rstAux!COD_CLIENTE)
            dtpDesde.SetFocus
            Codigo = ""
        End If
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
End Sub

Private Sub dtpDesde_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        dtpHasta.SetFocus
    End If
End Sub

Private Sub dtpHasta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        TxtGrafico.SelStart = 0: TxtGrafico.SelLength = Len(TxtGrafico.Text)
        TxtGrafico.SetFocus
    End If
End Sub

Private Sub Form_Load()
dtpDesde.Value = Date
dtpHasta.Value = Date
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "IMPRIMIR"
        Call REPORTE
  Case "SALIR"
     Unload Me
End Select
End Sub

Private Sub OptCliente_Click(Index As Integer)
    If OptCliente(0).Value = True Then
        FrmCliente.Visible = True
        FrmFechas.Visible = True
        TxtAbr_Cliente.SelStart = 0: TxtAbr_Cliente.SelLength = Len(TxtAbr_Cliente.Text)
        TxtAbr_Cliente.SetFocus
    ElseIf OptCliente(1).Value = True Then
        FrmCliente.Visible = False
        FrmFechas.Visible = True
        dtpDesde.SetFocus
    End If
End Sub

Private Sub TxtAbr_Cliente_Change()
stCod_Cliente = ""
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    BUSCACLIENTE 1
End If

End Sub
Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    Buscar
End Select
End Sub

Public Sub Buscar()
On Error GoTo Err_Buscar


If OptCliente(0).Value = True Then
    If Trim(TxtAbr_Cliente.Text) = "" Then MsgBox "Ingrese el cliente", vbCritical, "Mensaje": Exit Sub
    
    Screen.MousePointer = vbHourglass
    If ChkDetallado.Value = 0 Then
       STRsql = "EXEC AC_SM_PRODUCCION_ACABADOS_POR_LINEA '" & stCod_Cliente & "','" & Me.dtpDesde & "','" & Me.dtpHasta & "'"
    Else
       STRsql = "EXEC PL_MUESTRA_PACKINGLIST_CAJA_REALIZADAS 1,'" & stCod_Cliente & "','" & Me.dtpDesde & "','" & Me.dtpHasta & "', '" & Trim(TxtGrafico.Text) & "'"
    End If
Else
    Screen.MousePointer = vbHourglass
    If ChkDetallado.Value = 0 Then
       STRsql = "EXEC AC_SM_PRODUCCION_ACABADOS_POR_CLIENTE '" & Me.dtpDesde & "','" & Me.dtpHasta & "'"
    Else
       STRsql = "EXEC PL_MUESTRA_PACKINGLIST_CAJA_REALIZADAS 2,'','" & Me.dtpDesde & "','" & Me.dtpHasta & "', '" & Trim(TxtGrafico.Text) & "'"
    End If
End If

GridEX1.Redraw = False
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(STRsql, cCONNECT)
If ChkDetallado.Value = 0 Then
   GridEX1.FrozenColumns = 1
Else
   GridEX1.Columns("NUM_SECPACKING").width = 0
   GridEX1.Columns("COD_CLIENTE").width = 0
   GridEX1.Columns("DES_ESTCLI").width = 0
   
   GridEX1.Columns("NUM_PACKING").Caption = "Packing"
   GridEX1.Columns("Num_Caja").Caption = "Caja Nro."
   GridEX1.Columns("NUM_CAJA_CLIENTE").Caption = "Caja Cliente Nro."
   GridEX1.Columns("NOM_CLIENTE").Caption = "Cliente"
   GridEX1.Columns("NOM_TEMCLI").Caption = "Temporada"
   GridEX1.Columns("FABRIC").Caption = "Tela Principal"
   GridEX1.Columns("GRAFICO").Caption = "Grafico"
   GridEX1.Columns("COD_ESTCLI").Caption = "Estilo"
   GridEX1.Columns("COD_COLCLI").Caption = "Presentacion"
   GridEX1.Columns("COD_ORDPRO").Caption = "OP"
   GridEX1.Columns("COD_LINPRO").Caption = "Linea"
   GridEX1.Columns("DES_MODULO").Caption = "Modulo"
   GridEX1.Columns("TOTAL").Caption = "Total"

   GridEX1.Columns("NUM_PACKING").TextAlignment = jgexAlignCenter
   GridEX1.Columns("Num_Caja").TextAlignment = jgexAlignCenter
   GridEX1.Columns("NUM_CAJA_CLIENTE").TextAlignment = jgexAlignCenter
   GridEX1.Columns("NOM_CLIENTE").TextAlignment = jgexAlignLeft
   GridEX1.Columns("NOM_TEMCLI").TextAlignment = jgexAlignLeft
   GridEX1.Columns("FABRIC").TextAlignment = jgexAlignLeft
   GridEX1.Columns("COD_ESTCLI").TextAlignment = jgexAlignLeft
   GridEX1.Columns("COD_COLCLI").TextAlignment = jgexAlignLeft
   GridEX1.Columns("COD_ORDPRO").TextAlignment = jgexAlignCenter
   GridEX1.Columns("COD_LINPRO").TextAlignment = jgexAlignCenter
   GridEX1.Columns("DES_MODULO").TextAlignment = jgexAlignLeft
   GridEX1.Columns("TOTAL").TextAlignment = jgexAlignRight
   
   GridEX1.Columns("NUM_PACKING").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("Num_Caja").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("NUM_CAJA_CLIENTE").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("NOM_CLIENTE").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("NOM_TEMCLI").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("FABRIC").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("COD_ESTCLI").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("COD_COLCLI").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("COD_ORDPRO").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("COD_LINPRO").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("DES_MODULO").HeaderAlignment = jgexAlignCenter
   GridEX1.Columns("TOTAL").HeaderAlignment = jgexAlignCenter
   
   GridEX1.Columns("NUM_PACKING").width = 900
   GridEX1.Columns("Num_Caja").width = 900
   GridEX1.Columns("NUM_CAJA_CLIENTE").width = 1300
   GridEX1.Columns("NOM_CLIENTE").width = 1300
   GridEX1.Columns("NOM_TEMCLI").width = 1300
   GridEX1.Columns("FABRIC").width = 1300
   GridEX1.Columns("COD_ESTCLI").width = 800
   GridEX1.Columns("COD_COLCLI").width = 1300
   GridEX1.Columns("COD_ORDPRO").width = 800
   GridEX1.Columns("COD_LINPRO").width = 800
   GridEX1.Columns("DES_MODULO").width = 1500
    
   GridEX1.Columns("TOTAL").width = 1000
   GridEX1.FrozenColumns = 0
End If
GridEX1.Redraw = True
Screen.MousePointer = vbDefault

Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Inventario Saldos"
End Sub

Sub REPORTE()
Dim rs As New ADODB.Recordset
Dim oo As Object
Dim sTitulo As String
Dim sRuta_Logo As String
Dim varTipo As Integer

On Error GoTo ErrorImpresion
   
    If OptCliente(0).Value = True Then
        If Trim(TxtAbr_Cliente.Text) = "" Then MsgBox "Ingrese el cliente", vbCritical, "Mensaje": Exit Sub
    End If
        
    Screen.MousePointer = vbHourglass
    varTipo = 1
    If OptCliente(1).Value = True Then
        varTipo = 2
    End If

    Set oo = CreateObject("excel.application")
    
    oo.Visible = False
    If ChkDetallado.Value = 0 Then
        sTitulo = "Avance Encajado Acabados"
        oo.Workbooks.Open vRuta & "\RptAvanceEncajado.XLT"
        oo.Run "REPORTE", sTitulo, GridEX1.ADORecordset
    Else
        STRsql = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
        sRuta_Logo = DevuelveCampo(STRsql, cCONNECT)

        oo.Workbooks.Open vRuta & "\Rpt_CajasRealizadas_Acabados.XLTM"
        oo.Run "REPORTE", varTipo, stCod_Cliente, dtpDesde.Value, dtpHasta.Value, Trim(TxtGrafico.Text), sRuta_Logo, cCONNECT
    End If
    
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

Private Sub TxtGrafico_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt1.SetFocus
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))
    End If
End Sub
