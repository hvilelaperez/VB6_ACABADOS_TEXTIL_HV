VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmStockCajaPreDespacho 
   Caption         =   "Stock Cajas Pre-Despacho"
   ClientHeight    =   4455
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4005
   LinkTopic       =   "Form1"
   ScaleHeight     =   4455
   ScaleWidth      =   4005
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   840
      TabIndex        =   6
      Top             =   3840
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   "0~0~IMPRIMIR~True~True~&Imprimir~0~0~1~~0~False~False~&Imprimir~~1~0~SALIR~True~True~&Salir~0~0~2~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo de Reporte"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   480
      TabIndex        =   9
      Top             =   2520
      Width           =   3135
      Begin VB.OptionButton OptDetalle 
         Caption         =   "Detalle por Cliente OP"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   2055
      End
      Begin VB.OptionButton OptResumen 
         Caption         =   "Resumen por Cliente"
         Height          =   195
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   2055
      End
   End
   Begin VB.Frame FraCajaPreDespacho 
      Caption         =   "Estado de Caja Pre-Despacho"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   480
      TabIndex        =   8
      Top             =   840
      Width           =   3135
      Begin VB.OptionButton optStock 
         Caption         =   "Stock"
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   1215
      End
      Begin VB.OptionButton OptTerminadas 
         Caption         =   "Terminadas"
         Height          =   195
         Left            =   120
         TabIndex        =   2
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton OptRealizadas 
         Caption         =   "Realizadas"
         Height          =   195
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.ComboBox CmbAlmacen 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Text            =   "CmbAlmacen"
      Top             =   240
      Width           =   1935
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Caption         =   "Almacen :"
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FrmStockCajaPreDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
Dim strSQL As String
strSQL = "SELECT COD_ALMACEN + ' '+ NOM_ALMACEN FROM CF_ALMACEN WHERE flg_prendas_pre_despacho = 'S'"
CmbAlmacen.Text = DevuelveCampo(strSQL, cCONNECT)

OptRealizadas.Value = True
OptDetalle.Value = True

'OptRealizadas.SetFocus
End Sub

Private Sub FraCajaPreDespacho_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
            Reporte
        Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Reporte()
   On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    Dim strSQL As String
    Dim opcion As String
    Dim titulo As String
    Dim Subtitulo As String
    
    If OptRealizadas.Value = True And OptDetalle.Value = True Then
        titulo = "STOCKS CAJAS REALIZADAS PRE-DESPACHO"
        Subtitulo = "DETALLE POR CLIENTE OP"
        opcion = "1"
        strSQL = "CF_STOCKS_CAJAS_REALIZADAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    ElseIf OptRealizadas.Value = True And OptResumen.Value = True Then
        titulo = "STOCKS CAJAS REALIZADAS PRE-DESPACHO"
        Subtitulo = "RESUMEN POR CLIENTE"
        opcion = "2"
        strSQL = "CF_STOCKS_CAJAS_REALIZADAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    ElseIf OptTerminadas.Value = True And OptDetalle.Value = True Then
        titulo = "STOCKS CAJAS TERMINADAS PRE-DESPACHO"
        Subtitulo = "DETALLE POR CLIENTE OP"
        opcion = "1"
        strSQL = "CF_STOCKS_CAJAS_TERMINADAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    ElseIf OptTerminadas.Value = True And OptResumen.Value = True Then
        titulo = "STOCKS CAJAS TERMINADAS PRE-DESPACHO"
        Subtitulo = "RESUMEN POR CLIENTE"
        opcion = "2"
        strSQL = "CF_STOCKS_CAJAS_TERMINADAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    ElseIf optStock.Value = True And OptDetalle.Value = True Then
        titulo = "STOCKS CAJAS PRE-DESPACHO"
        Subtitulo = "DETALLE POR CLIENTE OP"
        opcion = "1"
        strSQL = "CF_STOCKS_CAJAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    ElseIf optStock.Value = True And OptResumen.Value = True Then
        titulo = "STOCKS CAJAS PRE-DESPACHO"
        Subtitulo = "RESUMEN POR CLIENTE"
        opcion = "2"
        strSQL = "CF_STOCKS_CAJAS_PRE_DESPACHO '" & Mid(CmbAlmacen.Text, 1, 2) & "','" & opcion & "'"
    End If
    
    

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
    
    
    oo.Workbooks.Open vRuta & "\rptStockCajasPreDespacho.XLT"
    
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, opcion, titulo, Subtitulo
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub OptDetalle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub OptRealizadas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        OptDetalle.SetFocus
    End If
End Sub



Private Sub OptResumen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        FunctButt1.SetFocus
    End If
End Sub



Private Sub optStock_KeyPress(KeyAscii As Integer)
    If KeyCode = "13" Then
        OptDetalle.SetFocus
    End If
End Sub

Private Sub OptTerminadas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        OptDetalle.SetFocus
    End If
End Sub
