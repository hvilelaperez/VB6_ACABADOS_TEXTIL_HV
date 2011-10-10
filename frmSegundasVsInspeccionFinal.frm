VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmSegundasVsInspeccionFinal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Segundas Vs Ingresos Inspeccion Final"
   ClientHeight    =   870
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6465
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   870
   ScaleWidth      =   6465
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   0
      TabIndex        =   4
      Top             =   -60
      Width           =   6465
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "&Aceptar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   3900
         TabIndex        =   2
         Top             =   405
         Width           =   1185
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5100
         TabIndex        =   3
         Top             =   405
         Width           =   1185
      End
      Begin MSComCtl2.DTPicker dtpFecFIN 
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   18677761
         CurrentDate     =   39988
      End
      Begin MSComCtl2.DTPicker dtpFecINI 
         Height          =   315
         Left            =   150
         TabIndex        =   0
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   18677761
         CurrentDate     =   39988
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Fin"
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
         Left            =   1680
         TabIndex        =   6
         Top             =   195
         Width           =   300
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Inicio"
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
         Left            =   150
         TabIndex        =   5
         Top             =   195
         Width           =   555
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   870
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmSegundasVsInspeccionFinal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSQL As String


Private Sub Form_Load()
    Dim cn As New ADODB.Connection
    Dim rs As ADODB.Recordset
    Dim cmd As New ADODB.Command
    Dim fecha As Date
    cn.Open cCONNECT
    Set rs = New ADODB.Recordset
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "tg_encuentra_fechas_ano_semana_dia"
    cmd.Parameters.Append cmd.CreateParameter("@fecha", adDate, adParamInput, , Date)
    cmd.Parameters.Append cmd.CreateParameter("@fec_inicio", adDate, adParamOutput)
    cmd.Parameters.Append cmd.CreateParameter("@fec_fin", adDate, adParamOutput)
    cmd.Execute
    fecha = cmd.Parameters.Item("@fec_inicio").Value
    cn.Close
    dtpFecINI.Value = fecha
    dtpFecFIN.Value = Date
End Sub

Private Sub cmdAceptar_Click()
    On Error GoTo SALTO_ERROR
    Dim iDIAS As Integer
    
    iDIAS = dtpFecFIN.Value - dtpFecINI.Value
    If iDIAS > 60 Then
        MsgBox "El rango de fechas indicado excede los 60 dias" & vbNewLine & _
               "permitidos para el reporte......", vbExclamation, Me.Caption
        Exit Sub
    End If
    
    Dim oRs As New Recordset
    Dim sFecINI As String
    Dim sFecFIN As String
    
    sFecINI = FormatDateTime(dtpFecINI.Value, vbShortDate)
    sFecFIN = FormatDateTime(dtpFecFIN.Value, vbShortDate)
    strSQL = "EXEC CF_MUESTRA_SEGUNDAS_VS_INGRESOS_INSPECCION_SALDOS '" & sFecINI & "', '" & sFecFIN & "'"
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión en el" & vbNewLine & _
               "rango de fechas indicado.....", vbExclamation
        Exit Sub
    End If
    
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    oo.Workbooks.Open vRuta & "\rptSegundasIngresosInspeccionFinal.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    
    
    oo.Run "reporte", sRutaLogo, oRs, sFecINI, sFecFIN
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub
