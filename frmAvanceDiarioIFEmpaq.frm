VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmAvanceDiarioIFEmpaq 
   Caption         =   "Avance Diario  IF- Empaque"
   ClientHeight    =   1515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   2700
   LinkTopic       =   "Form1"
   ScaleHeight     =   1515
   ScaleWidth      =   2700
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   1020
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   2700
      Begin VB.TextBox txtfecha 
         Height          =   285
         Left            =   165
         TabIndex        =   6
         Top             =   600
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   540
         TabIndex        =   0
         Top             =   255
         Width           =   570
      End
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   1995
         TabIndex        =   1
         Top             =   255
         Width           =   465
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "AÑO"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   165
         TabIndex        =   5
         Top             =   300
         Width           =   345
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "SEMANA"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   180
         Left            =   1305
         TabIndex        =   4
         Top             =   315
         Width           =   645
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   570
      Left            =   -40
      TabIndex        =   2
      Top             =   930
      Width           =   2760
      _ExtentX        =   4868
      _ExtentY        =   1005
      Custom          =   $"frmAvanceDiarioIFEmpaq.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   900
      ControlHeigth   =   550
      ControlSeparator=   10
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   2880
      Top             =   60
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmAvanceDiarioIFEmpaq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public CODIGO As String
Public DESCRIPCION As String
 
Private strSQL As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "IMPRES": Call Reporte
        Case "IMPDET": Call Reporte_01
        Case "CANCELAR": Unload Me
    End Select
End Sub

Sub Reporte()
    On Error GoTo ErrorImpresion
    
    Dim Rs As New Recordset
     
    Dim oo As Object
    Dim Ruta As String
    
    Ruta = ""
    Ruta = vRuta & "\RptAvanceDiarioIF_Empaque.XLT"
    
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False
    
    Dim sEmpresa As String
    
    strSQL = "Select Ruta_Logo=ISNULL(Ruta_Logo,'')  From SEGURIDAD..SEG_Empresas WHERE COD_EMPRESA = '" & Trim(vemp) & "'"
    sEmpresa = Trim(DevuelveCampo(strSQL, cCONNECT))
    oo.Run "reporte", sEmpresa, txtAnhioSem.Text, txtSemana.Text, cCONNECT, txtfecha.Text
    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAnhioSem_GotFocus()
    SelectionText txtAnhioSem
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtSemana_GotFocus()
    SelectionText txtSemana
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) <> "" Then
            Call Me.BUSCA_SEMANA(1)
        Else
            Call Me.BUSCA_SEMANA(2)
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub
 
Public Sub BUSCA_SEMANA(Tipo As Integer)
    On Error GoTo Fin
    
    Dim iCol As Long
    Dim strSQL  As String
    Dim rstAux  As New ADODB.Recordset
    
    If Tipo = "1" Then
        strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
    Else
        strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
    End If
    
    With frmBusquedaGeneral4
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
         CODIGO = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("SEMANA").Width = 1500
        .DGridLista.Columns("INTERVALO").Width = 3500
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If CODIGO <> "" And rstAux.RecordCount > 0 Then
            Me.txtSemana.Text = Trim(rstAux!SEMANA)
            Me.txtfecha.Text = Trim(rstAux!INTERVALO)
            FunctButt1.SetFocus
        End If
    End With
    Unload frmBusquedaGeneral4
    Set frmBusquedaGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    Exit Sub
Fin:
On Error Resume Next
    Unload frmBusquedaGeneral4
    Set frmBusquedaGeneral4 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Semana "
End Sub


Private Sub Reporte_01()
    On Error GoTo SALTO_ERROR
    Dim oRs As New Recordset
    
    strSQL = "exec cf_muestra_ingresos_inspeccion_final_ano_semana  '" & txtAnhioSem.Text & "', '" & txtSemana.Text & "','E','D'"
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
    oo.Workbooks.Open vRuta & "\rptAvanceDiarioIFEmpaque_Detallado.XLT"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", sRutaLogo, oRs, txtAnhioSem, txtSemana
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

