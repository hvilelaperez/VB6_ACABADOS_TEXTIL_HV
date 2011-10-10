VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmStockAlmacenPreSaldos 
   Caption         =   "Stock En Almacen Pre Saldos"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12135
   LinkTopic       =   "Form1"
   ScaleHeight     =   6195
   ScaleWidth      =   12135
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frm1 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11895
      Begin VB.TextBox txtCod_Almacen 
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   360
         Width           =   840
      End
      Begin VB.TextBox txtNombre_Almacen 
         Height          =   285
         Left            =   2400
         TabIndex        =   2
         Top             =   360
         Width           =   7050
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   10560
         TabIndex        =   3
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
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Almacen     :"
         Height          =   195
         Left            =   360
         TabIndex        =   4
         Top             =   405
         Width           =   885
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   7435
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmStockAlmacenPreSaldos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmStockAlmacenPreSaldos.frx":0352
      Column(2)       =   "frmStockAlmacenPreSaldos.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmStockAlmacenPreSaldos.frx":04BE
      FormatStyle(2)  =   "frmStockAlmacenPreSaldos.frx":05F6
      FormatStyle(3)  =   "frmStockAlmacenPreSaldos.frx":06A6
      FormatStyle(4)  =   "frmStockAlmacenPreSaldos.frx":075A
      FormatStyle(5)  =   "frmStockAlmacenPreSaldos.frx":0832
      FormatStyle(6)  =   "frmStockAlmacenPreSaldos.frx":08EA
      FormatStyle(7)  =   "frmStockAlmacenPreSaldos.frx":09CA
      FormatStyle(8)  =   "frmStockAlmacenPreSaldos.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmStockAlmacenPreSaldos.frx":12CE
      PrinterProperties=   "frmStockAlmacenPreSaldos.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   120
      TabIndex        =   5
      Top             =   5520
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   900
      Custom          =   $"frmStockAlmacenPreSaldos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   4440
      Top             =   5520
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStockAlmacenPreSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String

Public codigo As String
Public descripcion As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    BUSCAR
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "INGRESOSSEMANA"
        If Me.txtCod_Almacen = "" Then Exit Sub
        Dim frmIngSPS As New frmIngresosSemanalesAlmacenPreSaldos
        frmIngSPS.cod_almacen = Me.txtCod_Almacen

        frmIngSPS.Show 1
    Case "SALIR"
        Unload Me
  End Select
End Sub

Private Sub txtCod_Almacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Almacen.Text) = "" Then
            Call Me.BuscaAlmacen(3)
        Else
            Call Me.BuscaAlmacen(1)
        End If
    End If
End Sub

Private Sub txtNombre_Almacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtNombre_Almacen.Text) = "" Then
        Call Me.BuscaAlmacen(3)
      Else
         Call Me.BuscaAlmacen(2)
      End If
    End If
End Sub

Public Sub BuscaAlmacen(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " SELECT RTRIM(Cod_Almacen) as 'Codigo' , RTRIM(Nom_Almacen) AS 'DescripciÛn' FROM cf_almacen WHERE flg_pre_saldos = '*' AND "
    txtCod_Almacen = Trim(txtCod_Almacen)
    txtNombre_Almacen = Trim(txtNombre_Almacen)
    sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_Almacen   like '%" & Trim(txtCod_Almacen.Text) & "%'  "
    Case 2: strSQL = strSQL & " Nom_Almacen  like '%" & Trim(txtNombre_Almacen.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Almacen) as 'Codigo' , RTRIM(Nom_Almacen) AS 'DescripciÛn' FROM cf_almacen WHERE flg_pre_saldos = '*' "
    End Select
    
    
    txtCod_Almacen = ""
    txtNombre_Almacen = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        codigo = ""
        descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            codigo = .gexList.Value(.gexList.Columns("CODIGO").Index)
            descripcion = .gexList.Value(.gexList.Columns("DESCRIPCIÛN").Index)
        End If
        
        If codigo <> "" Then
            txtCod_Almacen = RTrim(codigo)
            txtNombre_Almacen = RTrim(descripcion)
        End If
        
            FunctButt1.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub



Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC CF_MUESTRA_STOCKS_ALMACEN_SALDOS_PRE '" & Me.txtCod_Almacen & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.FrozenColumns = 4
GridEX1.Columns("OP").Width = 600
GridEX1.Columns("Calidad").Width = 400

    


  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub


Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object
Dim strSQL As String
Dim sRuta_Logo As String

On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockAlmacenPreSaldos.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, sRuta_Logo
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
