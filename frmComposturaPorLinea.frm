VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmComposturaPorLinea 
   Caption         =   "Compostura por Linea Semana"
   ClientHeight    =   2385
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8055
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
   ScaleHeight     =   2385
   ScaleWidth      =   8055
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraSemana 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   150
      TabIndex        =   0
      Top             =   180
      Width           =   7740
      Begin VB.TextBox txtmes 
         Height          =   285
         Left            =   2640
         TabIndex        =   8
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   2640
         TabIndex        =   1
         Top             =   330
         Width           =   750
      End
      Begin VB.OptionButton Opt_Mensual 
         Caption         =   "Mensual"
         Height          =   375
         Left            =   1560
         TabIndex        =   7
         Top             =   700
         Width           =   1095
      End
      Begin VB.OptionButton Opt_Semana 
         Caption         =   "Semana"
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   645
         TabIndex        =   2
         Top             =   345
         Width           =   690
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   165
         TabIndex        =   4
         Top             =   405
         Width           =   405
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   300
         Left            =   3570
         TabIndex        =   3
         Top             =   480
         Width           =   3900
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3480
      TabIndex        =   5
      Top             =   1800
      Width           =   4470
      _ExtentX        =   7885
      _ExtentY        =   900
      Custom          =   $"frmComposturaPorLinea.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1400
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   180
      X2              =   7920
      Y1              =   1560
      Y2              =   1560
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   180
      Top             =   1800
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmComposturaPorLinea"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Codigo As String
Public Descripcion As String
Private strSQL As String

Private Sub Form_Load()
    strSQL = "SELECT ANO+SEMANA FROM TG_ANOSEM WHERE GETDATE() BETWEEN Fec_Inicio AND Fec_Fin"
    strSQL = DevuelveCampo(strSQL, cCONNECT)
    Me.txtAnhioSem.Text = Mid(strSQL, 1, 4)
    Me.txtSemana.Text = Mid(strSQL, 5, 2)
    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
    Me.txtmes.Enabled = False
    Me.txtmes.Text = ""
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
   Select Case ActionName
    Case "IMPRIMIR": Call Reporte
    Case "SALIR": Unload Me
    Case "INSPECCIONS": Imprimir_XLT
    End Select
End Sub

Private Sub Opt_Mensual_Click()
    HabilitaMant Me.FunctButt1, "INSPECCIONS/SALIR"
    Me.txtSemana.Text = ""
    Me.txtSemana.Enabled = False
    Me.txtmes.Enabled = True
    Me.txtmes.SetFocus
End Sub

Private Sub Opt_Semana_Click()
    HabilitaMant Me.FunctButt1, "INSPECCIONS/IMPRIMIR/SALIR"
    Me.txtmes.Text = ""
    Me.txtmes.Enabled = False
    Me.txtSemana.Enabled = True
    Me.txtSemana.SetFocus
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Sub Imprimir_XLT()
Dim strSQL As String
Dim uu As Object
Dim Adors As New ADODB.Recordset
Dim sLogo As String, sTitulo As String
Dim vAno As String, vVal As String, vLabel As String
On Error GoTo Fall
vAno = Me.txtAnhioSem.Text
vLabel = lblFecha.Caption

strSQL = "Select Ruta_Logo = Isnull(Ruta_Logo,0) from seguridad..seg_empresas where cod_empresa = '" & vemp & "'"
sLogo = DevuelveCampo(strSQL, cCONNECT)
If Me.Opt_Semana.Value = True Then
    sTitulo = "Semanal"
    vVal = Trim(Me.txtSemana.Text)
    strSQL = "exec ac_muestra_composturas_inspeccion_semanal_diario '" & vAno & "','" & vVal & "'"
Else
    sTitulo = "Mensual"
    vVal = Trim(Me.txtmes.Text)
    strSQL = "exec ac_muestra_composturas_inspeccion_mensual_semana '" & vAno & "','" & vVal & "'"
End If
Set Adors = CargarRecordSetDesconectado(strSQL, cCONNECT)
Set uu = CreateObject("excel.application")
    uu.workbooks.Open vRuta & "\Rpt_MuesCompInsp.XLT"
    uu.Visible = True
    uu.displayalerts = False
    uu.run "Reporte", Adors, vAno, vVal, sLogo, sTitulo, vLabel
    
Exit Sub
Fall:
MsgBox Err.Description
End Sub

Sub Reporte()
    Dim oo As Object
    Dim oRs As New Recordset
    Dim sRutaLogo As String
    Dim sTitulo As String

    strSQL = "SELECT Ruta_Logo From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    sRutaLogo = CStr(IIf(IsNull(sRutaLogo), "", sRutaLogo))
    
    sTitulo = lblFecha.Caption
    
    
    strSQL = "ac_muestra_composturas_inspeccion_semanal '" & txtAnhioSem & "', '" & txtSemana & "'"
    
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
        
    Set oo = CreateObject("excel.application")
    oo.workbooks.Open vRuta & "\rptComposturasporLineaSemana.XLT"
    oo.Visible = True
    oo.displayalerts = False

    oo.run "reporte", sRutaLogo, oRs, sTitulo
    Set oo = Nothing
    Exit Sub

Errox:
        MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_MES(Val(Me.txtmes.Text), Me.lblFecha)
        txtmes.Text = LPad(txtmes, 2, "0")
        Me.FunctButt1.SetFocus
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
    
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    Me.FunctButt1.SetFocus
End Sub

Public Sub BUSCA_MES(ByVal Mes As Integer, ByVal Label As Label)
On Error GoTo Fall
    Label.Caption = MonthName(Mes)
Exit Sub
Fall:
    MsgBox "No Existe Tal Mes", vbCritical
    Me.txtmes.Text = ""
    
End Sub
