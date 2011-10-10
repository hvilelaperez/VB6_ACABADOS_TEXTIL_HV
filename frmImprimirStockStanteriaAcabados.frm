VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmImprimirStockStanteriaAcabados 
   Caption         =   "Stock Estanteria Acabados"
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9060
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   9060
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame frmNivelAgrupamiento 
      Caption         =   "Nivel de Agrupamiento"
      Height          =   2055
      Left            =   120
      TabIndex        =   10
      Top             =   1680
      Width           =   3375
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   360
         TabIndex        =   15
         Top             =   1440
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmImprimirStockStanteriaAcabados.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Frame Frame2 
         Height          =   1215
         Left            =   240
         TabIndex        =   11
         Top             =   240
         Width           =   2775
         Begin VB.OptionButton optTalla 
            Caption         =   "Talla"
            Height          =   255
            Left            =   120
            TabIndex        =   14
            Top             =   840
            Width           =   1455
         End
         Begin VB.OptionButton optColor 
            Caption         =   "Color"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   480
            Width           =   1695
         End
         Begin VB.OptionButton optOP 
            Caption         =   "OP"
            Height          =   375
            Left            =   120
            TabIndex        =   12
            Top             =   120
            Width           =   1935
         End
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Busqueda Por"
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1935
      Begin VB.OptionButton optTodos 
         Caption         =   "Todos"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   1695
      End
      Begin VB.OptionButton optFabricaNP 
         Caption         =   "Fabrica/NP"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton optClienteTemporada 
         Caption         =   "Cliente/Temporada"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame fraClienteTemporada 
      Height          =   1575
      Left            =   2040
      TabIndex        =   18
      Top             =   -15
      Visible         =   0   'False
      Width           =   6855
      Begin VB.TextBox txtEstiloC 
         Height          =   285
         Left            =   1080
         TabIndex        =   30
         Top             =   960
         Width           =   1425
      End
      Begin VB.CommandButton cmdBuscaEstilo 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   2520
         TabIndex        =   26
         Top             =   960
         Width           =   300
      End
      Begin VB.TextBox txtNomEstiloC 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2880
         TabIndex        =   25
         Top             =   960
         Width           =   3030
      End
      Begin VB.TextBox TxtNom_Cliente 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2280
         TabIndex        =   24
         Top             =   240
         Width           =   2160
      End
      Begin VB.TextBox TxtAbr_Cliente 
         Height          =   285
         Left            =   1080
         TabIndex        =   23
         Top             =   240
         Width           =   825
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2160
         TabIndex        =   22
         Top             =   600
         Width           =   3030
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   21
         Top             =   600
         Width           =   300
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1920
         TabIndex        =   20
         Tag             =   "..."
         Top             =   240
         Width           =   300
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   19
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Estilo"
         Height          =   195
         Left            =   120
         TabIndex        =   28
         Top             =   960
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   120
         TabIndex        =   27
         Top             =   600
         Width           =   810
      End
   End
   Begin VB.Frame fraFabricaNP 
      Height          =   1575
      Left            =   2040
      TabIndex        =   4
      Top             =   0
      Width           =   6855
      Begin VB.TextBox txtEstilo 
         Height          =   285
         Left            =   3960
         TabIndex        =   9
         Top             =   600
         Width           =   2760
      End
      Begin VB.TextBox TxtOP 
         Height          =   285
         Left            =   3240
         MaxLength       =   5
         TabIndex        =   8
         Top             =   600
         Width           =   735
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   720
         MaxLength       =   5
         TabIndex        =   5
         Top             =   600
         Width           =   555
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   1680
         TabIndex        =   7
         Top             =   600
         Width           =   1200
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   330
         Left            =   1320
         TabIndex        =   6
         Top             =   600
         Width           =   330
      End
      Begin VB.Label Label3 
         Caption         =   "NP"
         Height          =   255
         Left            =   3000
         TabIndex        =   17
         Top             =   600
         Width           =   495
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   645
         Width           =   525
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5640
      Top             =   2160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmImprimirStockStanteriaAcabados"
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
Dim sCod_Fabrica As String
Dim nivelAgrupamiento As String


Public Codigo As String
Public Descripcion As String
Public TipoAdd As String





Private Sub Form_Load()
fraFabricaNP.Visible = True
optOP.Value = True
End Sub





Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "IMPRIMIR"
   
    optOP.SetFocus
  Case "SALIR"
    Unload Me
End Select
End Sub



Public Function BUSCAR()
'Dim sCod_FabricaA As String
'On Error GoTo errores
''
'If opcion = "1" Then
'     sCod_FabricaA = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
'End If
''strSQL = "AC_SM_PAQUETE '" & Opcion & "','" & sCod_FabricaA & "','" & TxtOP & "','" & stCod_Cliente & "','" & txtCod_TemCli & "','" & Trim(txtEstiloC) & "','" & PaqInicial & "','" & PaqFinal & "','" & txtCodPresentacion & "'"
'strSQL = "EXEC AC_CONSULTA_STOCK_STANTERIA_ACABADOS '" & opcion & "','" & sCod_FabricaA & "','" & TxtOP & "','" & stCod_Cliente & "','" & txtCod_TemCli & "','" & Trim(txtEstiloC) & "','" & nivelAgrupamiento & "'"
'
''strSQL = VBsprintf(strSQL, IIf(OptTrabajador, "1", "2"), Txtcod_Fabrica, TxtTip_Trabajador, TxtCod_Trabajador, DTPFec_Inicio.Value)
'
'GridEX1.ClearFields
'Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'
''GridEX1.Columns("Correlativo").Width = 350
''GridEX1.Columns("COD_ORDPRO").Width = 600
''GridEX1.Columns("COD_ESTPRO").Width = 600
''GridEX1.Columns("COD_TALLA").Width = 3400
'If nivelAgrupamiento = 0 Then
'    GridEX1.Columns("COD_PRESENT").Width = 0
'    GridEX1.Columns("DES_PRESENT").Width = 0
'    GridEX1.Columns("COD_TALLA").Width = 0
'End If
'If nivelAgrupamiento = 1 Then
'    GridEX1.Columns("COD_TALLA").Width = 0
'End If
''
''
''
''
''
''GridEX1.Columns("COD_FABRICA").Width = 0
'
'GridEX1.FrozenColumns = 1
'
'Exit Function
'errores:
'    errores Err.Number
End Function

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub optClienteTemporada_Click()

'DActivaControles Me, "A", "txtCodEstCli/TxtNomEstcli/txtCod_TemCli/TxtNomtemcli/txtAbr_Cliente/txtEstiloC/txtNomEstiloC"
'DActivaControles Me, "D", "TxtOrdpro/TxtCod_EstiloPropio/TxtDes_EstiloPropio"
'txtAbr_Cliente.SetFocus
txtAbr_Fabrica.Text = ""
txtNom_Fabrica.Text = ""
Me.TxtNom_Cliente = ""
Me.TxtOP = ""
Me.txtEstilo = ""

fraFabricaNP.Visible = False
fraClienteTemporada.Visible = True
opcion = "2"
TxtAbr_Cliente.SetFocus
End Sub

Private Sub optColor_Click()
nivelAgrupamiento = 1

End Sub

Private Sub optFabricaNP_Click()


fraFabricaNP.Visible = True
fraClienteTemporada.Visible = False

Me.TxtAbr_Cliente = ""
Me.TxtNom_Cliente = ""
Me.txtCod_TemCli = ""
Me.txtNom_TemCli = ""
Me.txtEstiloC = ""
Me.txtNomEstiloC = ""
TxtOP.Text = ""
txtEstilo.Text = ""


'txtAbr_Fabrica.SetFocus

opcion = "1"

codigoFa = txtAbr_Fabrica
Proceso = ""

txtAbr_Fabrica.SetFocus

End Sub

Private Sub optOP_Click()
nivelAgrupamiento = 0
End Sub

Private Sub optTalla_Click()
nivelAgrupamiento = 2
End Sub

Private Sub optTodos_Click()

fraClienteTemporada.Visible = False
fraFabricaNP.Visible = False

txtAbr_Fabrica.Text = ""
txtNom_Fabrica.Text = ""
Me.TxtNom_Cliente = ""
Me.TxtOP = ""
Me.txtEstilo = ""

Me.TxtAbr_Cliente = ""
Me.TxtNom_Cliente = ""
Me.txtCod_TemCli = ""
Me.txtNom_TemCli = ""
Me.txtEstiloC = ""
Me.txtNomEstiloC = ""
sCod_Fabrica = ""
opcion = 3

End Sub



Private Sub TxtAbr_Cliente_Change()
stCod_Cliente = ""
End Sub
Private Sub TxtAbr_Cliente_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
    BUSCACLIENTE 1
End If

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

Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'If Trim(txtCod_TemCli.Text) = "" Then
            Call BUSCA_TEMPORADA(1)
        'Else
'            strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(TxtAbr_Cliente.Text) & "'"
'            strSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cConnect) & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
'            txtNom_TemCli.Text = DevuelveCampo(strSQL, cConnect)
            
          '  HabilitaMant Me.FBEstCli, ""
           ' HabilitaMant Me.FBEstPro, ""
            
           ' FBBuscar.SetFocus
        'End If
    End If
End Sub



Private Sub txtEstiloC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Busca_Estilo (1)
    End If
End Sub



Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then

        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        sCod_Fabrica = DevuelveCampo(strSQL, cCONNECT)

        TxtOP.Text = Format(Trim(TxtOP.Text), "00000")
        If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & sCod_Fabrica & "' AND cod_ordpro = '" & TxtOP.Text & "'", cCONNECT) > 0 Then
            strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
            Me.txtEstilo.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & DevuelveCampo(strSQL, cCONNECT) & "' AND a.Cod_OrdPro = '" & TxtOP.Text & "'", cCONNECT)
            Me.optOP.SetFocus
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
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtAbr_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.TxtOP.SetFocus
End Sub



Private Sub BUSCACLIENTE(opcion As Integer)
'On Error GoTo Fin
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
        .CARGAR_DATOS
        
        .DGridLista.Columns("Cod_cliente").Visible = False
        .DGridLista.Columns("Abr_Cliente").width = 1000
        .DGridLista.Columns("Nom_Cliente").width = 3000
        .Campo = 1
        'Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        'If rstAux.RecordCount > 1 Then .Show vbModal
        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtAbr_Cliente = Trim(rstAux!Abr_Cliente)
            TxtNom_Cliente = Trim(rstAux!Nom_Cliente)
            stCod_Cliente = Trim(rstAux!Cod_Cliente)
          '  FunctButt1.SetFocus
          
          
          
        txtCod_TemCli.Text = ""
        txtNom_TemCli.Text = ""
        txtCod_TemCli.Enabled = True
        'txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        
        txtEstiloC.Text = ""
        txtNomEstiloC.Text = ""
        
        txtCod_TemCli.SetFocus
        Codigo = ""
        End If
        
        
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub

'On Error Resume Next
'    Unload frmBusqGeneral
'    Set frmBusqGeneral = Nothing
'    rstAux.Close
'    Set rstAux = Nothing
'    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
'    "Búsqueda "
End Sub

Private Sub BUSCA_TEMPORADA(opcion As Integer)
    Dim oTipo As New frmBusqGeneral1
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
    strSQL = "SELECT  Cod_TemCli as Codigo, Nom_TemCli as Descripcion FROM  TG_TemCli WHERE cod_cliente ='" & stCod_Cliente & "' and "
    'oTipo.SQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cConnect) & "'"
    
    txtCod_TemCli = Trim(txtCod_TemCli)
    txtNom_TemCli = Trim(txtNom_TemCli)
    Select Case opcion
    Case 1: strSQL = strSQL & "Cod_TemCli like '%" & txtCod_TemCli & "%'"
    Case 2: strSQL = strSQL & "Nom_TemCli like '%" & txtNom_TemCli & "%'"
    End Select
    txtCod_TemCli = ""
    txtNom_TemCli = ""
    oTipo.sQuery = strSQL
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtCod_TemCli.Text = Codigo
        txtNom_TemCli.Text = Descripcion
        txtEstiloC.SetFocus
        cmdBuscaEstilo.Enabled = True
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
    
    'FBBuscar.SetFocus
End Sub

Private Sub Busca_Estilo(tipo As Integer)
    Dim oTipo As New frmBusqGeneral1
    Dim Rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    
    
    oTipo.sQuery = "UP_SEL_ESTCLITEMPA  '" & stCod_Cliente & "','" & txtCod_TemCli & "','" & Me.txtEstiloC & "'"
    
    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtEstiloC.Text = Codigo
        txtNomEstiloC.Text = Descripcion
        optOP.SetFocus
    End If
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
    
    'FBBuscar.SetFocus
End Sub

Sub Reporte()

Dim Rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptStockStanteriaAcabados.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", opcion, sCod_Fabrica, TxtOP, stCod_Cliente, txtCod_TemCli, Trim(txtEstiloC), nivelAgrupamiento, cCONNECT
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub
