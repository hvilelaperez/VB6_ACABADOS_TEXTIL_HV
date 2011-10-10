VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEmbSaldoPrendas 
   Caption         =   "Stock Estanteria Acabados"
   ClientHeight    =   5190
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8625
   LinkTopic       =   "Form1"
   ScaleHeight     =   5190
   ScaleWidth      =   8625
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame fraClienteTemporada 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   8415
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   2160
         TabIndex        =   3
         Tag             =   "..."
         Top             =   240
         Width           =   300
      End
      Begin VB.TextBox TxtAbr_Cliente 
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   240
         Width           =   825
      End
      Begin VB.TextBox TxtNom_Cliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2520
         TabIndex        =   1
         Top             =   240
         Width           =   3360
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   6960
         TabIndex        =   5
         Top             =   240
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
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   240
         Width           =   480
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3495
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   8445
      _ExtentX        =   14896
      _ExtentY        =   6165
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmEmbSaldoPrendas.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmEmbSaldoPrendas.frx":0352
      Column(2)       =   "frmEmbSaldoPrendas.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmEmbSaldoPrendas.frx":04BE
      FormatStyle(2)  =   "frmEmbSaldoPrendas.frx":05F6
      FormatStyle(3)  =   "frmEmbSaldoPrendas.frx":06A6
      FormatStyle(4)  =   "frmEmbSaldoPrendas.frx":075A
      FormatStyle(5)  =   "frmEmbSaldoPrendas.frx":0832
      FormatStyle(6)  =   "frmEmbSaldoPrendas.frx":08EA
      FormatStyle(7)  =   "frmEmbSaldoPrendas.frx":09CA
      FormatStyle(8)  =   "frmEmbSaldoPrendas.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmEmbSaldoPrendas.frx":12CE
      PrinterProperties=   "frmEmbSaldoPrendas.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   3082
      TabIndex        =   7
      Top             =   4560
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmEmbSaldoPrendas.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   120
      TabIndex        =   8
      Top             =   4560
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~Verdadero~Verdadero~&Imprimir~0~0~1~~0~Falso~Falso~&Imprimir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6840
      Top             =   4560
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmEmbSaldoPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim opcion As String
Dim codigoFa As String
Dim Proceso As String
Dim stCod_Cliente As String
Dim scod_fabrica As String
Dim nivelAgrupamiento As String


Public Codigo As String
Public Descripcion As String
Public TipoAdd As String



Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC SM_MUESTRA_tg_embarque_saldos '" & TxtAbr_Cliente.Text & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 4
    

GridEX1.Columns("Correlativo").Caption = "Correlativo"
GridEX1.Columns("Correlativo").Width = 800

GridEX1.Columns("Cod_Cliente").Caption = "CodCliente"
GridEX1.Columns("Cod_Cliente").Width = 1000

GridEX1.Columns("Fec_Creacion").Caption = "FecCreacion"
GridEX1.Columns("Fec_Creacion").Width = 1000

GridEX1.Columns("Fec_Despacho").Caption = "FecDespacho"
GridEX1.Columns("Fec_Despacho").Width = 1000

GridEX1.Columns("Observaciones").Caption = "Observaciones"
GridEX1.Columns("Observaciones").Width = 3000

GridEX1.Columns("Num_Prendas").Caption = "Num_Prendas"
GridEX1.Columns("Num_Prendas").Width = 1000

  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Inventario Saldos"
End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Case "VER DETALLE"
    If GridEX1.RowCount = 0 Then Exit Sub
    Frm_Detalle_Saldos_Prendas.scorre_cliente = GridEX1.Value(GridEX1.Columns("correlativo").Index)
    Frm_Detalle_Saldos_Prendas.MOSTRAR
    Frm_Detalle_Saldos_Prendas.Show 1
    Set Frm_Detalle_Saldos_Prendas = Nothing
   
Case "SALIR"
   Unload Me

End Select
End Sub

Private Sub TxtAbr_Cliente_Change()
stCod_Cliente = ""
End Sub

Private Sub TxtAbr_Cliente_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    
    BUSCACLIENTE 1
End If

End Sub
Private Sub BUSCACLIENTE(opcion As Integer)

Dim rstAux As ADODB.Recordset
    
    strSQL = "SELECT Cod_cliente,Abr_Cliente, Nom_Cliente FROM tg_CLIENTE WHERE "
    
    TxtAbr_Cliente = Trim(TxtAbr_Cliente)
    TxtNom_Cliente = Trim(TxtNom_Cliente)
    Select Case opcion
    Case 1: strSQL = strSQL & "Abr_Cliente like '%" & TxtAbr_Cliente & "%' order by Abr_Cliente"
    Case 2: strSQL = strSQL & "Nom_Cliente like '%" & TxtNom_Cliente & "%' order by Abr_Cliente"
    End Select
    TxtAbr_Cliente = ""
    TxtNom_Cliente = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Cod_cliente").Visible = False
        .DGridLista.Columns("Abr_Cliente").Width = 1000
        .DGridLista.Columns("Nom_Cliente").Width = 3000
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
