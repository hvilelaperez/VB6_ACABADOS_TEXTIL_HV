VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmTiempoStandard 
   Caption         =   "Tiempo Standard Estilo"
   ClientHeight    =   5700
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10725
   LinkTopic       =   "Form1"
   ScaleHeight     =   5700
   ScaleWidth      =   10725
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   7
      Top             =   120
      Width           =   10530
      Begin VB.TextBox txtAbr_Cliente 
         Height          =   285
         Left            =   795
         TabIndex        =   0
         Top             =   285
         Width           =   615
      End
      Begin VB.TextBox txtCod_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   5520
         MaxLength       =   3
         TabIndex        =   2
         Top             =   300
         Width           =   495
      End
      Begin VB.CommandButton cmdBusca_Temporada 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   285
         Left            =   6120
         TabIndex        =   5
         Top             =   300
         Width           =   300
      End
      Begin VB.TextBox txtDes_Cliente 
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   300
         Width           =   2325
      End
      Begin VB.TextBox txtNom_TemCli 
         Enabled         =   0   'False
         Height          =   285
         Left            =   6360
         TabIndex        =   3
         Top             =   300
         Width           =   2205
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1440
         TabIndex        =   4
         Tag             =   "..."
         Top             =   300
         Width           =   300
      End
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   9120
         TabIndex        =   6
         Top             =   120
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Cliente"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   345
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Temporada"
         Height          =   195
         Left            =   4440
         TabIndex        =   8
         Top             =   360
         Width           =   810
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4440
      Left            =   0
      TabIndex        =   10
      Top             =   1080
      Width           =   9045
      _ExtentX        =   15954
      _ExtentY        =   7832
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmTiempoStandard.frx":0000
      Column(2)       =   "frmTiempoStandard.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmTiempoStandard.frx":016C
      FormatStyle(2)  =   "frmTiempoStandard.frx":02A4
      FormatStyle(3)  =   "frmTiempoStandard.frx":0354
      FormatStyle(4)  =   "frmTiempoStandard.frx":0408
      FormatStyle(5)  =   "frmTiempoStandard.frx":04E0
      FormatStyle(6)  =   "frmTiempoStandard.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmTiempoStandard.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   1110
      Left            =   9240
      TabIndex        =   11
      Top             =   1440
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   1958
      Custom          =   $"frmTiempoStandard.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmTiempoStandard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sCodSector As String
Dim vCod_Cliente As String
Public sOperacion As String


Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ASIGTIEMPO"
     If GridEX1.RowCount = 0 Then Exit Sub
    
     vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
     frmCliTemSecOperaciones.sCodSector = sCodSector
     frmCliTemSecOperaciones.sTemCli = txtCod_TemCli.Text
     frmCliTemSecOperaciones.sCodCliente = vCod_Cliente
     frmCliTemSecOperaciones.sEstCli = Trim$(GridEX1.Value(GridEX1.Columns("Cod_EstCli").Index))
     frmCliTemSecOperaciones.sOperacion = sOperacion
     frmCliTemSecOperaciones.BUSCAR
     frmCliTemSecOperaciones.Show 1
     Set frmCliTemSecOperaciones = Nothing

    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub txtAbr_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtAbr_Cliente.Text) = "" Then
            cmdBusCliente_Click
        Else
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente LIKE '" & Trim(txtAbr_Cliente.Text) & "%'"
            txtDes_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            txtCod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            txtCod_TemCli.SetFocus

        End If
    End If
End Sub


Private Sub cmdBusCliente_Click()
    Dim oTipo As New frmBusqGeneral2
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me
    oTipo.sQuery = "SELECT Abr_Cliente as Código, nom_cliente as Descripción FROM TG_Cliente ORDER BY Abr_Cliente"
    oTipo.CARGAR_DATOS
    oTipo.DGridLista.Columns(1).Width = 5000
    oTipo.Show 1
    If Codigo <> "" Then
        txtAbr_Cliente.Text = Codigo
        txtDes_Cliente.Text = Descripcion
        txtCod_TemCli.Enabled = True
        txtNom_TemCli.Enabled = True
        cmdBusca_Temporada.Enabled = True
        txtCod_TemCli.SetFocus
        Codigo = ""
    End If
    Set oTipo = Nothing
    Set rs = Nothing
End Sub

Private Sub TxtDes_Cliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Len(txtDes_Cliente) > 4 Then
            strSQL = "SELECT Abr_Cliente FROM TG_CLIENTE WHERE Nom_Cliente LIKE '" & Trim(txtDes_Cliente.Text) & "%'"
            txtAbr_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            strSQL = "SELECT Nom_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            txtDes_Cliente.Text = DevuelveCampo(strSQL, cCONNECT)
            txtCod_TemCli.Enabled = True
            txtNom_TemCli.Enabled = True
            cmdBusca_Temporada.Enabled = True
            txtCod_TemCli.SetFocus
        Else
            MsgBox ("El Texto Ingresado debe contar con un mínimo de 5 caracteres")
            txtDes_Cliente.SetFocus
        End If
    End If
End Sub


Private Sub txtCod_TemCli_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_TemCli.Text) = "" Then
            Call BUSCA_TEMPORADA
        Else
            strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
            strSQL = "SELECT Nom_TemCli FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "' AND Cod_TemCli='" & txtCod_TemCli.Text & "'"
            txtNom_TemCli.Text = DevuelveCampo(strSQL, cCONNECT)
            FBBuscar.SetFocus
        End If
    End If
End Sub
    
Private Sub cmdBusca_Temporada_Click()
    Call BUSCA_TEMPORADA
    FBBuscar.SetFocus
End Sub


Private Sub BUSCA_TEMPORADA()
    Dim oTipo As New frmBusqGeneral2
    Dim rs As New ADODB.Recordset
    Set oTipo.oParent = Me

    strSQL = "SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'"
    oTipo.sQuery = "SELECT  Cod_TemCli as Código, Nom_TemCli as Descripción FROM TG_TemCli WHERE Cod_Cliente='" & DevuelveCampo(strSQL, cCONNECT) & "'"

    oTipo.CARGAR_DATOS
    oTipo.Show 1
    If Codigo <> "" Then
        txtCod_TemCli.Text = Codigo
        txtNom_TemCli.Text = Descripcion
    End If
    Set oTipo = Nothing
    Set rs = Nothing

    FBBuscar.SetFocus
End Sub

Public Sub BUSCAR()
On Error GoTo Err_Buscar
vCod_Cliente = DevuelveCampo("SELECT Cod_Cliente FROM TG_CLIENTE WHERE Abr_Cliente='" & Trim(txtAbr_Cliente.Text) & "'", cCONNECT)
strSQL = "EXEC TG_MUESTRA_ESTILOS_CLIENTE_TEMPORADA '" & vCod_Cliente & "','" & txtCod_TemCli.Text & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Columns("Cod_EstCli").Width = 2500
GridEX1.Columns("Des_EstCli").Width = 6000
GridEX1.FrozenColumns = 2
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub


