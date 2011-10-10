VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmSaldosMuestrasProtos 
   Caption         =   "Stocks Saldos Muestras / Protos"
   ClientHeight    =   5910
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11250
   LinkTopic       =   "Form1"
   ScaleHeight     =   5910
   ScaleWidth      =   11250
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   1455
      Left            =   2640
      TabIndex        =   13
      Top             =   2160
      Visible         =   0   'False
      Width           =   7095
      Begin VB.TextBox txtubicacion 
         Height          =   285
         Left            =   1080
         TabIndex        =   15
         Top             =   360
         Width           =   5850
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   2280
         TabIndex        =   14
         Top             =   720
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmSaldosMuestrasProtos.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Ubicación :"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   405
         Width           =   810
      End
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   11175
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   4680
         TabIndex        =   4
         Top             =   240
         Width           =   1560
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   4080
         MaxLength       =   5
         TabIndex        =   3
         Top             =   240
         Width           =   555
      End
      Begin VB.TextBox TxtOP 
         Height          =   285
         Left            =   6720
         MaxLength       =   5
         TabIndex        =   5
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtEstilo 
         Height          =   285
         Left            =   7440
         TabIndex        =   6
         Top             =   240
         Width           =   2040
      End
      Begin VB.TextBox txtCod_Almacen 
         Height          =   285
         Left            =   1080
         TabIndex        =   0
         Top             =   240
         Width           =   375
      End
      Begin VB.TextBox txtNombre_Almacen 
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   240
         Width           =   1575
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   9840
         TabIndex        =   7
         Top             =   150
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
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   3480
         TabIndex        =   12
         Top             =   285
         Width           =   525
      End
      Begin VB.Label Label3 
         Caption         =   "NP"
         Height          =   255
         Left            =   6360
         TabIndex        =   11
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Almacen :"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   240
         Width           =   735
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   0
      TabIndex        =   9
      Top             =   960
      Width           =   11175
      _ExtentX        =   19711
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
      ImagePicture1   =   "frmSaldosMuestrasProtos.frx":0097
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmSaldosMuestrasProtos.frx":03E9
      Column(2)       =   "frmSaldosMuestrasProtos.frx":04B1
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmSaldosMuestrasProtos.frx":0555
      FormatStyle(2)  =   "frmSaldosMuestrasProtos.frx":068D
      FormatStyle(3)  =   "frmSaldosMuestrasProtos.frx":073D
      FormatStyle(4)  =   "frmSaldosMuestrasProtos.frx":07F1
      FormatStyle(5)  =   "frmSaldosMuestrasProtos.frx":08C9
      FormatStyle(6)  =   "frmSaldosMuestrasProtos.frx":0981
      FormatStyle(7)  =   "frmSaldosMuestrasProtos.frx":0A61
      FormatStyle(8)  =   "frmSaldosMuestrasProtos.frx":0F19
      ImageCount      =   1
      ImagePicture(1) =   "frmSaldosMuestrasProtos.frx":1365
      PrinterProperties=   "frmSaldosMuestrasProtos.frx":16B7
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   120
      TabIndex        =   10
      Top             =   5280
      Width           =   6255
      _ExtentX        =   11033
      _ExtentY        =   900
      Custom          =   $"frmSaldosMuestrasProtos.frx":188F
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   3000
      Top             =   5280
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmSaldosMuestrasProtos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim sCod_Fabrica As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Dim flgMuestra As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "BUSCAR"
        BUSCAR
    End Select
End Sub


Public Sub BUSCAR()
    On Error GoTo Err_Buscar
    
    Set GridEX1.ADORecordset = Nothing
    
       strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        sCod_Fabrica = DevuelveCampo(strSQL, cCONNECT)
    
    strSQL = "EXEC CF_CONSULTA_STOCKS_SALDOS_PROTOS '" & Me.txtCod_Almacen & "','" & sCod_Fabrica & "','" & TxtOP & "'"


    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.FrozenColumns = 4


    GridEX1.ColumnHeaderHeight = 500
    GridEX1.Columns("Nom_Cliente").Caption = "Nombre Cliente"
    GridEX1.Columns("Nom_Cliente").Width = 1200
    GridEX1.Columns("Temporada").Caption = "Temporada"
    GridEX1.Columns("Temporada").Width = 1200
    GridEX1.Columns("Estilo_Cliente").Caption = "Estilo Cliente"
    GridEX1.Columns("Estilo_Cliente").Width = 1400
    GridEX1.Columns("Est_Propio").Caption = "Estilo Propio"
    GridEX1.Columns("Est_Propio").Width = 1000
    GridEX1.Columns("NP").Caption = "NP"
    GridEX1.Columns("NP").Width = 600
    GridEX1.Columns("Combo").Caption = "Combo"
    GridEX1.Columns("Combo").Width = 1200
    GridEX1.Columns("Talla").Caption = "Talla"
    GridEX1.Columns("Talla").Width = 600
    
    strSQL = "SELECT FLG_SALDOS_MUESTRAS ,FLG_SALDOS_protos FROM CF_ALMACEN WHERE COD_ALMACEN = '" & Me.txtCod_Almacen.Text & "'"
    If DevuelveCampo(strSQL, cCONNECT) = "S" Then
        flgMuestra = "S"
        GridEX1.Columns("Requeridas").Caption = "Requeridas"
        GridEX1.Columns("Requeridas").Width = 600
        GridEX1.Columns("Cortadas").Caption = "Cortadas"
        GridEX1.Columns("Cortadas").Width = 600
        GridEX1.Columns("Acabadas").Caption = "Acabadas"
        GridEX1.Columns("Acabadas").Width = 600
        GridEX1.Columns("Enviadas_a_Cliente").Caption = "Enviadas_a_Cliente"
        GridEX1.Columns("Enviadas_a_Cliente").Width = 600
         GridEX1.Columns("Cod_Talla").Width = 0
          GridEX1.Columns("Cod_Calidad").Width = 0
    Else
        flgMuestra = "N"
    End If
   
    GridEX1.Columns("Stock_Actual").Caption = "Stock Actual"
    GridEX1.Columns("Stock_Actual").Width = 600
    GridEX1.Columns("Stock_Inicial").Caption = "Stock Inicial"
    GridEX1.Columns("Stock_Inicial").Width = 600
    GridEX1.Columns("Fec_Ingreso").Caption = "Fecha Ingreso"
    GridEX1.Columns("Fec_Ingreso").Width = 1000
    GridEX1.Columns("cod_present").Caption = "Cod. Present"
    GridEX1.Columns("cod_present").Width = 600
    GridEX1.Columns("cod_fabrica").Caption = "Cod. Fabrica"
    GridEX1.Columns("cod_fabrica").Width = 600


    Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Dim strSQL As String
    Dim sCod_Fabrica As String
    Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "VERDETMOV"
        If txtCod_Almacen = "" Then
            MsgBox "No se ingreso almacen. Verifique..", vbInformation, Me.Caption
            Exit Sub
        End If
        If GridEX1.RowCount = 0 Then
            MsgBox "OP es requerida. Verifique..", vbInformation, Me.Caption
            Exit Sub
        End If
        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        sCod_Fabrica = DevuelveCampo(strSQL, cCONNECT)

        Dim oFrm As New frmVerDetalleMov
        oFrm.cod_almacen = txtCod_Almacen.Text
        oFrm.cod_fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
        oFrm.cod_ordpro = GridEX1.Value(GridEX1.Columns("NP").Index)
        oFrm.cod_present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
        oFrm.cod_talla = GridEX1.Value(GridEX1.Columns("Talla").Index)

        oFrm.MOSTRAR
        oFrm.Show 1
    Case "DETPROTO"
        If txtCod_Almacen = "" Then
            MsgBox "No se ingreso almacen. Verifique..", vbInformation, Me.Caption
            Exit Sub
        End If
        If GridEX1.RowCount = 0 Then
            MsgBox "NumMovStk es requerida. Verifique..", vbInformation, Me.Caption
            Exit Sub
        End If
        On Error GoTo lbl
        Dim oFrm1 As New frmVerDetalleMov
        oFrm1.cod_almacen = txtCod_Almacen.Text
        oFrm1.nummovstk = GridEX1.Value(GridEX1.Columns("Num_ID").Index)
        oFrm1.cod_fabrica = GridEX1.Value(GridEX1.Columns("cod_fabrica").Index)
        oFrm1.cod_ordpro = GridEX1.Value(GridEX1.Columns("NP").Index)
        oFrm1.cod_present = GridEX1.Value(GridEX1.Columns("cod_present").Index)
        oFrm1.cod_talla = GridEX1.Value(GridEX1.Columns("Talla").Index)
        oFrm1.MostrarDetalleProtos
        oFrm1.Show 1
        Exit Sub
lbl:
        MsgBox "Opcion no valida para el tipo de busqueda. Verifique..", vbInformation, Me.Caption
        Exit Sub
    Case "UBICACION"
        Frame2.Visible = True
        txtubicacion.Text = GridEX1.Value(GridEX1.Columns("UBICACION").Index)
        txtubicacion.SetFocus
        
    Case "SALIR"
        Unload Me
    End Select
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call Guardar
        Frame2.Visible = False
        BUSCAR
    Case "CANCELAR"
        Frame2.Visible = False
End Select
End Sub

Sub Guardar()
    On Error GoTo Salvar_DatosErr
    
    Dim FLG_SALDOS_MUESTRAS As String, FLG_SALDOS_PROTOS As String
    
    FLG_SALDOS_MUESTRAS = DevuelveCampo("SELECT FLG_SALDOS_MUESTRAS FROM CF_ALMACEN WHERE COD_ALMACEN = '" & Me.txtCod_Almacen.Text & "'", cCONNECT)
    FLG_SALDOS_PROTOS = DevuelveCampo("SELECT FLG_SALDOS_PROTOS FROM CF_ALMACEN WHERE COD_ALMACEN = '" & Me.txtCod_Almacen.Text & "'", cCONNECT)
    
    If FLG_SALDOS_MUESTRAS = "S" Then
        strSQL = "EXEC CF_MODIFICA_UBICACION_STOCKS_SALDOS_PROTOS '" & Me.txtCod_Almacen.Text & "','" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "','" & GridEX1.Value(GridEX1.Columns("NP").Index) & "','" & GridEX1.Value(GridEX1.Columns("cod_present").Index) & "','" & GridEX1.Value(GridEX1.Columns("Talla").Index) & "','" & GridEX1.Value(GridEX1.Columns("Cod_Calidad").Index) & "',0,'" & txtubicacion.Text & "'"
    End If
    
    If FLG_SALDOS_PROTOS = "S" Then
        strSQL = "EXEC CF_MODIFICA_UBICACION_STOCKS_SALDOS_PROTOS '" & Me.txtCod_Almacen.Text & "','','','','',''," & GridEX1.Value(GridEX1.Columns("Num_Id").Index) & ",'" & txtubicacion.Text & "'"
    End If
    ExecuteCommandSQL cCONNECT, strSQL
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub


Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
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

    strSQL = " SELECT RTRIM(Cod_Almacen) as 'Codigo' , RTRIM(Nom_Almacen) AS 'Descripción' FROM cf_almacen WHERE (FLG_SALDOS_MUESTRAS = 'S' OR FLG_SALDOS_PROTOS = 'S') AND "
    txtCod_Almacen = Trim(txtCod_Almacen)
    txtNombre_Almacen = Trim(txtNombre_Almacen)
    sField = txtCod_Almacen
    Select Case opcion
    Case 1: strSQL = strSQL & " Cod_Almacen   like '%" & Trim(txtCod_Almacen.Text) & "%'  "
    Case 2: strSQL = strSQL & " Nom_Almacen  like '%" & Trim(txtNombre_Almacen.Text) & "%' "
    Case 3: strSQL = " SELECT RTRIM(Cod_Almacen) as 'Codigo' , RTRIM(Nom_Almacen) AS 'Descripción' FROM cf_almacen WHERE (FLG_SALDOS_MUESTRAS = 'S' OR FLG_SALDOS_PROTOS = 'S') "
    End Select


    txtCod_Almacen = ""
    txtNombre_Almacen = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos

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
            txtCod_Almacen = RTrim(Codigo)
            txtNombre_Almacen = RTrim(Descripcion)
            Me.txtAbr_Fabrica.SetFocus
        End If

    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        sCod_Fabrica = DevuelveCampo(strSQL, cCONNECT)

        TxtOP.Text = Format(Trim(TxtOP.Text), "00000")
        If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & sCod_Fabrica & "' AND cod_ordpro = '" & TxtOP.Text & "'", cCONNECT) > 0 Then
            strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
            Me.txtEstilo.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & DevuelveCampo(strSQL, cCONNECT) & "' AND a.Cod_OrdPro = '" & TxtOP.Text & "'", cCONNECT)
            Me.FunctButt1.SetFocus
        Else
            MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
        End If
    End If

End Sub


Public Sub BUSCA_FABRICA(tipo As Integer)
    Select Case tipo
    Case 1:
        strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
        Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
    Case 2, 3:
        Dim oTipo As New frmBusqGeneral1
        Dim Rs As New ADODB.Recordset
        Set oTipo.oParent = Me

        If tipo = 2 Then
            oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
        Else
            oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Abr_Fabrica"
        End If

        oTipo.Cargar_Datos
        oTipo.Show 1
        If Codigo <> "" Then
            Me.txtAbr_Fabrica.Text = Trim(Codigo)
            Me.txtNom_Fabrica.Text = Trim(Descripcion)
            Me.TxtOP.SetFocus
        End If
        Set oTipo = Nothing
        Set Rs = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.TxtOP.SetFocus
End Sub

Sub Reporte()

    Dim Rs As New ADODB.Recordset
    Dim oo As Object
    Dim strSQL As String
    Dim sRuta_Logo As String

    On Error GoTo ErrorImpresion
    
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStocksSaldosMuestrasProtos.XLT"

    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "REPORTE", GridEX1.ADORecordset, Me.txtNom_Fabrica, Me.TxtOP & "-" & Me.txtEstilo, Me.txtNombre_Almacen.Text, flgMuestra, sRuta_Logo
    'oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    Exit Sub
    Resume
ErrorImpresion:
    Set oo = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtubicacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    End If

End Sub
