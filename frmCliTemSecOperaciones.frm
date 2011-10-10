VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCliTemSecOperaciones 
   Caption         =   "Detalle"
   ClientHeight    =   4740
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   ScaleHeight     =   4740
   ScaleWidth      =   10590
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4440
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8685
      _ExtentX        =   15319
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
      Column(1)       =   "frmCliTemSecOperaciones.frx":0000
      Column(2)       =   "frmCliTemSecOperaciones.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmCliTemSecOperaciones.frx":016C
      FormatStyle(2)  =   "frmCliTemSecOperaciones.frx":02A4
      FormatStyle(3)  =   "frmCliTemSecOperaciones.frx":0354
      FormatStyle(4)  =   "frmCliTemSecOperaciones.frx":0408
      FormatStyle(5)  =   "frmCliTemSecOperaciones.frx":04E0
      FormatStyle(6)  =   "frmCliTemSecOperaciones.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmCliTemSecOperaciones.frx":0678
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   2310
      Left            =   9120
      TabIndex        =   1
      Top             =   480
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   4075
      Custom          =   $"frmCliTemSecOperaciones.frx":0850
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCliTemSecOperaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public sCodSector As String
Public sCodCliente As String
Public sTemCli As String
Public sEstCli As String
Public sOperacion As String



Public Sub BUSCAR()
On Error GoTo Err_Buscar
strSQL = "EXEC Tg_Up_MAn_EstcliTem_Operaciones_Sectores 'V','" & sCodCliente & "','" & sTemCli & "','" & sEstCli & "','','" & sCodSector & "',0"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Columns("Descripcion").Width = 4000
GridEX1.Columns("Tiempo_Estandar").Width = 2800
GridEX1.FrozenColumns = 3
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
 
  Case "ADICIONAR"
  
        Load frmMantEstCliTemOpeSector
        frmMantEstCliTemOpeSector.sAccion = "I"
        frmMantEstCliTemOpeSector.sCodCliente = sCodCliente
        frmMantEstCliTemOpeSector.sCodTemCli = sTemCli
        frmMantEstCliTemOpeSector.sCodEstCli = sEstCli
        frmMantEstCliTemOpeSector.sCodSector = sCodSector
        frmMantEstCliTemOpeSector.Caption = "Adicionar Sectores Operaciones "
        frmMantEstCliTemOpeSector.Show 1
        BUSCAR
        Set frmMantEstCliTemOpeSector = Nothing
        
        
 Case "MODIFICAR"
 Dim vcod As String, fnuevo As Boolean
 
  
        Load frmMantEstCliTemOpeSector
        frmMantEstCliTemOpeSector.sAccion = "U"
        frmMantEstCliTemOpeSector.TxtCodOperacion.Enabled = False
        frmMantEstCliTemOpeSector.TxtDesOperacion.Enabled = False
        frmMantEstCliTemOpeSector.TxtTiempoEstandar = Trim$(GridEX1.Value(GridEX1.Columns("tiempo_estandar").Index))
        frmMantEstCliTemOpeSector.TxtCodOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
        frmMantEstCliTemOpeSector.TxtDesOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Descripcion").Index))
         frmMantEstCliTemOpeSector.sCodCliente = sCodCliente
        frmMantEstCliTemOpeSector.sCodTemCli = sTemCli
        frmMantEstCliTemOpeSector.sCodEstCli = sEstCli
        frmMantEstCliTemOpeSector.sCodSector = sCodSector
        vcod = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
        frmMantEstCliTemOpeSector.Caption = "Modificar Sectores Operaciones "
        frmMantEstCliTemOpeSector.Show 1
        BUSCAR
        fnuevo = GridEX1.Find(1, jgexEqual, vcod)
        Set frmMantEstCliTemOpeSector = Nothing
        
 Case "ELIMINAR"
 Call ELIMINAR
    
  Case "SALIR"
     Unload Me
End Select
End Sub


Private Sub ELIMINAR()

Dim vOperacion As String
Dim vTiempoEstandar As String
On Error GoTo errGrabar

If GridEX1.RowCount = 0 Then Exit Sub
 
 vOperacion = Trim$(GridEX1.Value(GridEX1.Columns("Operacion").Index))
 vTiempoEstandar = Trim$(GridEX1.Value(GridEX1.Columns("tiempo_estandar").Index))

strSQL = "Tg_Up_MAn_EstcliTem_Operaciones_Sectores 'D','" & sCodCliente & "','" & sTemCli & "','" & sEstCli & "','" & vOperacion & "','" & sCodSector & "','" & vTiempoEstandar & "'"
         
     If (MsgBox("Esta seguro que desea eliminar el Sector Operacion?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox ("Se elimino correctamente")
        Call BUSCAR
            
      End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub
