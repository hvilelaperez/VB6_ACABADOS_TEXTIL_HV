VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmRegistroSector 
   Caption         =   "Registro de Operaciones , Tiempos y Avances  por Sector Manufactura"
   ClientHeight    =   7095
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10815
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   10815
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraClienteTemporada 
      Height          =   975
      Left            =   0
      TabIndex        =   3
      Top             =   120
      Width           =   9255
      Begin VB.TextBox TxtDes_Sector 
         Height          =   285
         Left            =   2040
         TabIndex        =   1
         Top             =   360
         Width           =   3360
      End
      Begin VB.TextBox TxtCodSector 
         Height          =   285
         Left            =   840
         TabIndex        =   0
         Top             =   360
         Width           =   825
      End
      Begin VB.CommandButton cmdBusCliente 
         Caption         =   "..."
         Height          =   285
         Left            =   1680
         TabIndex        =   4
         Tag             =   "..."
         Top             =   360
         Width           =   300
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   5880
         TabIndex        =   2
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
         Caption         =   "Sector"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   465
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5760
      Left            =   0
      TabIndex        =   6
      Top             =   1200
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   10160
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
      Column(1)       =   "frmRegistroSector.frx":0000
      Column(2)       =   "frmRegistroSector.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmRegistroSector.frx":016C
      FormatStyle(2)  =   "frmRegistroSector.frx":02A4
      FormatStyle(3)  =   "frmRegistroSector.frx":0354
      FormatStyle(4)  =   "frmRegistroSector.frx":0408
      FormatStyle(5)  =   "frmRegistroSector.frx":04E0
      FormatStyle(6)  =   "frmRegistroSector.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmRegistroSector.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   5235
      Left            =   9480
      TabIndex        =   7
      Top             =   1440
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   9234
      Custom          =   $"frmRegistroSector.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   650
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   120
      Top             =   5400
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRegistroSector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String


Private Sub BUSCASECTOR(Opcion As Integer)

Dim rstAux As ADODB.Recordset
    
    strSQL = " select Cod_Secconf as Sector,Des_secconf as Descripcion from cf_sectores_confeccion where  "
    
    TxtCodSector = Trim(TxtCodSector)
    TxtDes_Sector = Trim(TxtDes_Sector)
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Secconf like '%" & TxtCodSector & "%' and  cod_secconf in ('AC','CO')"
    Case 2: strSQL = strSQL & "Des_secconf like '%" & TxtDes_Sector & "%'and  cod_secconf in ('AC','CO')"
    End Select
    TxtCodSector = ""
    TxtDes_Sector = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Sector").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 2500
        '.DGridLista.Columns("Nom_Cliente").Width = 3000
        '.Campo = 1

        Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodSector = Trim(rstAux!Sector)
            TxtDes_Sector = Trim(rstAux!Descripcion)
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


Private Sub cmdBusCliente_Click()
BUSCASECTOR 1
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 
 If TxtCodSector.Text = "" Then
 MsgBox "Ingrese el Sector..", vbCritical, "Consultar"
 Else
 BUSCAR
 End If

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
 
  Case "ADICIONAR"
 
       If TxtCodSector.Text = "" Then Exit Sub
  
        Load frmAdicionarSector
        frmAdicionarSector.sAccion = "I"
        frmAdicionarSector.sCodSector = TxtCodSector.Text
        frmAdicionarSector.Caption = "Adicionar Sectores Operaciones "
        frmAdicionarSector.Show 1
        BUSCAR
        Set frmAdicionarSector = Nothing
        
    Case "MODIFICAR"
       If GridEX1.RowCount = 0 Then Exit Sub
       Dim vcod As String, fnuevo As Boolean
        Load frmAdicionarSector
        frmAdicionarSector.sAccion = "U"
        vcod = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
        frmAdicionarSector.sCodSector = TxtCodSector.Text
        frmAdicionarSector.TxtDescripcion.Text = Trim$(GridEX1.Value(GridEX1.Columns("Descripcion").Index))
        frmAdicionarSector.sOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
        frmAdicionarSector.Caption = "Modificar Sectores Operaciones "
        frmAdicionarSector.Show 1
        BUSCAR
        fnuevo = GridEX1.Find(2, jgexEqual, vcod)
        Set frmAdicionarSector = Nothing
    
    Case "ELIMINAR"
        Call ELIMINAR
        
    Case "TIEMPOSTD"
    If GridEX1.RowCount = 0 Then Exit Sub
    frmTiempoStandard.sCodSector = Trim$(GridEX1.Value(GridEX1.Columns("Sector").Index))
    frmTiempoStandard.sOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
    frmTiempoStandard.Show 1
    
     Case "AVADIARIO"
     If GridEX1.RowCount = 0 Then Exit Sub
     Load frmAvanceDiario
     frmAvanceDiario.sCodSector = Trim$(GridEX1.Value(GridEX1.Columns("Sector").Index))
     frmAvanceDiario.sOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
     frmAvanceDiario.BUSCAR
     frmAvanceDiario.Show 1
     Set frmAvanceDiario = Nothing
  Case "ASIGMODULO"
  
  If Trim(TxtCodSector.Text) = "" Then
  MsgBox "Ingrese un Sector", vbCritical, "Consultar Sector"
  Exit Sub
  
  End If
  
  frmAsigModOperarios.sCodSector = TxtCodSector.Text
  If Trim(TxtCodSector.Text) = "CO" Then
  frmAsigModOperarios.Caption = "Asignacion de Modulos a Operarios Trabajadores de Corte"
  Else
  frmAsigModOperarios.Caption = "Asignacion de Modulos a Operarios Trabajadores de Acabados"
  End If
  
  
  frmAsigModOperarios.Show 1
  Set frmAsigModOperarios = Nothing
  
  
  Case "SALIR"
     Unload Me
End Select
End Sub

Private Sub TxtCodSector_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
    BUSCASECTOR 1
End If
End Sub

Private Sub TxtDes_Sector_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    BUSCASECTOR 2
End If

End Sub

Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC Cf_Up_MAn_Sectores_Operaciones_Generales '" & Me.TxtCodSector & "','V',''"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Columns("Descripcion").Width = 6000
GridEX1.FrozenColumns = 3
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub



Private Sub ELIMINAR()
Dim sCodSector As String
Dim sOperacion As String

On Error GoTo errGrabar

If GridEX1.RowCount = 0 Then Exit Sub


 sCodSector = Trim$(GridEX1.Value(GridEX1.Columns("Sector").Index))
 sOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))

   strSQL = "Cf_Up_MAn_Sectores_Operaciones_Generales '" & sCodSector & "','D','" & sOperacion & "',''"
 
        
      If (MsgBox("Esta seguro que desea eliminar el Sector Operacion?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox ("Se elimino correctamente")
       Call BUSCAR
            
      End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub

