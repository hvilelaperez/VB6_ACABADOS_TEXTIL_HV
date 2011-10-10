VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmEfici_Incentivo_Inspecc_reprocesos 
   Caption         =   "Eficiencia Incentivo Inspección Reprocesos"
   ClientHeight    =   2280
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7935
   LinkTopic       =   "Form1"
   ScaleHeight     =   2280
   ScaleWidth      =   7935
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox TxtSemana 
      Height          =   285
      Left            =   1920
      TabIndex        =   2
      Top             =   1200
      Width           =   735
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2640
      TabIndex        =   1
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmEfici_Incentivo_Inspecc_reprocesos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   1080
      TabIndex        =   6
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Semana :"
      Height          =   255
      Left            =   1080
      TabIndex        =   5
      Top             =   1200
      Width           =   735
   End
   Begin VB.Label LblSemana 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2880
      TabIndex        =   4
      Top             =   1200
      Width           =   4815
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      Caption         =   "Eficiencia Incentivo Semanal de Trabajadores - Inspección Reprocesos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      TabIndex        =   3
      Top             =   120
      Width           =   5295
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmEfici_Incentivo_Inspecc_reprocesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CODIGO, DESCRIPCION As String

Private Sub Form_Load()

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
    
    strSQL = "UP_PROCESA_INCENTIVO_SEMANAL_INSPECCION_REPROCESOS  '" & Trim(TxtAnio) & "','" & Trim(TxtSemana) & "'"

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
    oo.Workbooks.Open vRuta & "\rptEfici_Incentivo_Inspeccion_Reprocesos.XLT"
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & TxtAnio & "  SEMANA :" & LblSemana
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub




Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtSemana.SetFocus
    End If
End Sub

Private Sub TxtSemana_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.TxtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
            
        End If
        Me.FunctButt1.SetFocus
'''    Else
'''        Call SoloNumeros(Me.TxtSemana, KeyAscii, False, 0, 2)
End If
End Sub

Public Sub BUSCA_SEMANA(tipo As Integer)
Dim strSQL As String

    Select Case tipo
        Case 1:
                    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' AND SEMANA = '" & Me.TxtSemana.Text & "' order by Fec_Inicio"
                    Me.LblSemana.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If CODIGO <> "" Then
                        Me.TxtSemana.Text = Trim(CODIGO)
                        Me.LblSemana.Caption = Trim(DESCRIPCION)
                        CODIGO = "": DESCRIPCION = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    Me.FunctButt1.SetFocus
End Sub




