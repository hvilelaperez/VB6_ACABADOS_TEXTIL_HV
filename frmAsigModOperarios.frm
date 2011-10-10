VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAsigModOperarios 
   Caption         =   "Asignacion de Modulos a Operarios Trabajadores"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   12600
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrBuscar 
      Caption         =   "Argumentos de Busqueda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   10680
      Begin VB.CommandButton cmdMantModulos 
         Caption         =   "....."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8040
         TabIndex        =   1
         ToolTipText     =   "Mantenimiento Modulos"
         Top             =   405
         Width           =   495
      End
      Begin VB.TextBox txtDesModulo 
         Height          =   285
         Left            =   4440
         MaxLength       =   50
         TabIndex        =   2
         Top             =   360
         Width           =   3495
      End
      Begin VB.TextBox txtCodModulo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3840
         MaxLength       =   3
         TabIndex        =   0
         Top             =   360
         Width           =   495
      End
      Begin MSComCtl2.DTPicker txtFecha 
         Height          =   285
         Left            =   1080
         TabIndex        =   3
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   503
         _Version        =   393216
         Format          =   16384001
         CurrentDate     =   38868
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   525
         Left            =   9000
         TabIndex        =   4
         Top             =   240
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   926
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1300
         ControlHeigth   =   500
         ControlSeparator=   40
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Fecha :"
         Height          =   195
         Left            =   360
         TabIndex        =   7
         Top             =   405
         Width           =   540
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Modulo :"
         Height          =   195
         Left            =   3120
         TabIndex        =   6
         Top             =   405
         Width           =   615
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   6420
      Left            =   0
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   960
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   11324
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
      Column(1)       =   "frmAsigModOperarios.frx":0000
      Column(2)       =   "frmAsigModOperarios.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmAsigModOperarios.frx":016C
      FormatStyle(2)  =   "frmAsigModOperarios.frx":02A4
      FormatStyle(3)  =   "frmAsigModOperarios.frx":0354
      FormatStyle(4)  =   "frmAsigModOperarios.frx":0408
      FormatStyle(5)  =   "frmAsigModOperarios.frx":04E0
      FormatStyle(6)  =   "frmAsigModOperarios.frx":0598
      FormatStyle(7)  =   "frmAsigModOperarios.frx":0678
      FormatStyle(8)  =   "frmAsigModOperarios.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmAsigModOperarios.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   1365
      Left            =   10920
      TabIndex        =   9
      Top             =   1560
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   2408
      Custom          =   $"frmAsigModOperarios.frx":09AC
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmAsigModOperarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSql As String
Public Codigo As String
Public Descripcion As String
Public sCodSector As String
Private Sub BUSCAR()

Dim sSQl As String
Dim oGroup As GridEX20.JSGroup
Dim oFormat As JSFormatStyle


If sCodSector = "AC" Then

sSQl = "Ac_Muestra_Trabajadores_Acabado_Fecha_Modulo '" & txtFecha & "','" & txtCodModulo.Text & "'"

Else
sSQl = "ac_muestra_trabajadores_corte_fecha_modulo '" & txtFecha & "','" & txtCodModulo.Text & "'"

End If


Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sSQl, cCONNECT)

CONFIGURA_GRID

GridEX1.ContinuousScroll = True
  
End Sub

Sub CONFIGURA_GRID()

  GridEX1.Columns("Cod_Fabrica").Visible = False
  GridEX1.Columns("Tip_Trabajador").Visible = False
  GridEX1.Columns("Cod_Trabajador").Visible = False
  GridEX1.Columns("Codigo").Width = 630
  GridEX1.Columns("Trabajador").Width = 4095
  GridEX1.Columns("Fec_Ingreso").Width = 1500
  GridEX1.Columns("Cod_Modulo").Width = 1500
  GridEX1.Columns("Cod_Modulo").Caption = "Cod Modulo"

End Sub

Private Sub cmdMantModulos_Click()
frmMantModulos.sCodSector = sCodSector
If sCodSector = "AC" Then
frmMantModulos.Caption = "Mantenimiento de Modulos de Acabados"
Else
frmMantModulos.Caption = "Mantenimiento de Modulos de Corte"
End If

frmMantModulos.Show 1
Set frmMantModulos = Nothing

End Sub

Private Sub Form_Load()
txtFecha.Value = Date
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ADDMOV"
    
    If DevuelveCampo("Select isnull(Count(*),0) From Ac_Modulos_Produccion Where Cod_Modulo = '" & txtCodModulo & "'", cCONNECT) = 0 Then
    MsgBox "Ingrese un Modulo Valido", vbInformation, "AVISO"
    txtCodModulo.SetFocus
    Exit Sub
    End If
  
  
    With frmMuestraTrabaj
    .Caption = "Asignacion / Desasigancion del Modulo " & txtDesModulo & " Fecha :" & txtFecha
    .strfecha = txtFecha
    .sCodSector = sCodSector
    .strCod_Modulo = txtCodModulo
    .Carga_Grillas
    .Show 1
    BUSCAR
   End With
  
        
    Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  BUSCAR
End Sub


Private Sub BUSCA_MODULO()

Dim rstAux As ADODB.Recordset
    
    strSql = "cf_muestra_modulos_produccion '" & sCodSector & "'"
    
    txtCodModulo = Trim(txtCodModulo)
    txtDesModulo = Trim(txtDesModulo)
    txtCodModulo = ""
    txtDesModulo = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSql
        .Cargar_Datos
        .Caption = "Busqueda de Modulos"
        .DGridLista.Columns("Cod_Modulo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 2500
        
         Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodModulo = Trim(rstAux!Cod_Modulo)
            txtDesModulo = Trim(rstAux!Descripcion)
     
            FunctButt2.SetFocus
            Codigo = ""
        End If
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
End Sub

Private Sub TxtCodModulo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 BUSCA_MODULO
 End If
End Sub

Private Sub TxtDesModulo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 BUSCA_MODULO
 End If
End Sub
