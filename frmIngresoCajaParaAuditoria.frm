VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmIngresoCajaParaAuditoria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cajas en Auditoria"
   ClientHeight    =   6420
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10020
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10020
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1005
      Left            =   30
      TabIndex        =   3
      Top             =   -60
      Width           =   9465
      Begin VB.OptionButton optsalida 
         Caption         =   "Salida"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   600
         Width           =   2175
      End
      Begin VB.OptionButton optingresos 
         Caption         =   "Ingreso"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   2175
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   345
         Left            =   4050
         TabIndex        =   0
         Top             =   390
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   609
         _Version        =   393216
         Format          =   16449537
         CurrentDate     =   39833
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   8040
         TabIndex        =   5
         Top             =   300
         Width           =   1245
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3390
         TabIndex        =   4
         Top             =   465
         Width           =   585
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4755
      Left            =   30
      TabIndex        =   1
      Top             =   960
      Width           =   9465
      _ExtentX        =   16695
      _ExtentY        =   8387
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmIngresoCajaParaAuditoria.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmIngresoCajaParaAuditoria.frx":0352
      Column(2)       =   "frmIngresoCajaParaAuditoria.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmIngresoCajaParaAuditoria.frx":04BE
      FormatStyle(2)  =   "frmIngresoCajaParaAuditoria.frx":05F6
      FormatStyle(3)  =   "frmIngresoCajaParaAuditoria.frx":06A6
      FormatStyle(4)  =   "frmIngresoCajaParaAuditoria.frx":075A
      FormatStyle(5)  =   "frmIngresoCajaParaAuditoria.frx":0832
      FormatStyle(6)  =   "frmIngresoCajaParaAuditoria.frx":08EA
      FormatStyle(7)  =   "frmIngresoCajaParaAuditoria.frx":09CA
      FormatStyle(8)  =   "frmIngresoCajaParaAuditoria.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmIngresoCajaParaAuditoria.frx":12CE
      PrinterProperties=   "frmIngresoCajaParaAuditoria.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   570
      Left            =   720
      TabIndex        =   2
      Top             =   5760
      Width           =   8490
      _ExtentX        =   14975
      _ExtentY        =   1005
      Custom          =   $"frmIngresoCajaParaAuditoria.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   550
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   30
      Top             =   5790
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmIngresoCajaParaAuditoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private sopcion As String
Private strSQL As String

Public Sub cmdBuscar_Click()

If optingresos.Value = True Then
    strSQL = "EXEC AC_MUESTRA_CAJAS_PARA_AUDITAR_DIA '" & FormatDateTime(dtpFecha.Value, vbShortDate) & "'"
Else
    strSQL = "EXEC Ac_Muestra_Cajas_Auditadas_Dia '" & FormatDateTime(dtpFecha.Value, vbShortDate) & "'"
End If
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
End Sub

Private Sub Form_Load()
    Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad
    
    dtpFecha.Value = Date
    sopcion = "1"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(ActionName)
        Case "INGRESAR":
            With frmAgregaCajaParaAuditoria
                Set .Parent = Me
                .sopcion = sopcion
                .lblFecha.Caption = FormatDateTime(dtpFecha.Value, vbShortDate)
                .Show 1
            End With
            If GridEX1.RowCount > 0 Then
                GridEX1.Row = GridEX1.RowCount
                GridEX1.SetFocus
            End If
        Case "IMPRIMIR"
            If sopcion = "1" Then
            Call Imprimir1
             
            End If
            
        Case "ELIMINAR"
            Call EliminarCaja
            
        Case "IMPSTOCK"
        Call ImprimirStockAcabado
        
          Case "IMPSALIDA"
             Call Imprimir2
          
        Case "SALIR":
            Unload Me
    End Select
End Sub


Public Sub ImprimirStockAcabado()
 On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    

    Dim oo As Object
    Dim sRutaLogo As String
 
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    
    'strSQL = "EXEC CF_MUESTRA_STOCKS_EN_AUDITORIA_ACABADOS"
    'Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    oo.Workbooks.Open vRuta & "\rptMuestraCajasStockAcabado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", cCONNECT, sRutaLogo
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub EliminarCaja()
    If MsgBox("Desea borrar la caja para que no sea auditada.......", vbQuestion + vbYesNo) = vbNo Then
        GridEX1.SetFocus
        Exit Sub
    End If
    
    On Error GoTo SALTO_ERROR
    
    Dim sCaja As String
    
    sCaja = GridEX1.Value(GridEX1.Columns("NUM_CAJA").Index)
    If sopcion = "1" Then
        strSQL = "EXEC AC_ACTUALIZA_CAJAS_PARA_AUDITAR_DIA 'D', '" & sCaja & "','" & FormatDateTime(dtpFecha, vbShortDate) & "'"
    Else
        strSQL = "EXEC Ac_Actualiza_Cajas_Auditadas_Dia 'D', '" & sCaja & "','" & FormatDateTime(dtpFecha, vbShortDate) & "'"
    End If
    Call ExecuteSQL(cCONNECT, strSQL)
    Call cmdBuscar_Click
    If GridEX1.RowCount > 0 Then
        GridEX1.Row = 0
        GridEX1.SetFocus
    End If
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical
End Sub

Private Sub Imprimir2()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
'    strSQL = "EXEC CF_MUESTRA_CAJAS_EN_AUDITORIA"
    strSQL = "EXEC Ac_Muestra_Cajas_Auditadas_Dia '" & FormatDateTime(dtpFecha.Value, vbShortDate) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptMuestraCajasParaAuditoriaSalida.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo, dtpFecha.Value, cCONNECT
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Imprimir1()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
'    strSQL = "EXEC CF_MUESTRA_CAJAS_EN_AUDITORIA"
    strSQL = "EXEC AC_MUESTRA_CAJAS_PARA_AUDITAR_DIA '" & FormatDateTime(dtpFecha.Value, vbShortDate) & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
'    oo.Workbooks.Open vRuta & "\rptIngresosCajasParaAuditoria.XLT"
    oo.Workbooks.Open vRuta & "\rptMuestraCajasParaAuditoria.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, sTitulo, dtpFecha.Value, cCONNECT
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub optingresos_Click()
    sopcion = "1"
End Sub

Private Sub optsalida_Click()
    sopcion = "2"
End Sub
