VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmProduccion_Inspeccion_Reprocesos_Calidad 
   Caption         =   "Prod. inspección Reprocesos por calidad"
   ClientHeight    =   4035
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5790
   LinkTopic       =   "Form1"
   ScaleHeight     =   4035
   ScaleWidth      =   5790
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtOP 
      Height          =   285
      Left            =   1800
      TabIndex        =   10
      Top             =   3000
      Width           =   615
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   5535
      Begin VB.OptionButton OptFecha 
         Caption         =   "Fecha"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton OptAnioSemana 
         Caption         =   "Año / Semana"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   960
         Width           =   1455
      End
      Begin VB.TextBox TxtAnio 
         Height          =   285
         Left            =   1680
         TabIndex        =   4
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox TxtSemana 
         Height          =   285
         Left            =   1680
         TabIndex        =   3
         Top             =   1320
         Width           =   615
      End
      Begin MSComCtl2.DTPicker DtpFecha 
         Height          =   375
         Left            =   1680
         TabIndex        =   7
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   19005441
         CurrentDate     =   40983
      End
      Begin VB.Label LblRango 
         BackColor       =   &H8000000A&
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
         Left            =   2400
         TabIndex        =   8
         Top             =   1320
         Width           =   3015
      End
   End
   Begin VB.TextBox TxtCod_Fabrica 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   2640
      Width           =   615
   End
   Begin VB.TextBox TxtDes_Fabrica 
      Height          =   285
      Left            =   2400
      TabIndex        =   0
      Top             =   2640
      Width           =   3135
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1680
      TabIndex        =   9
      Top             =   3480
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmProduccion_Inspeccion_Reprocesos_Calidad.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Producción Inspección Reprocesos por Calidad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1320
      TabIndex        =   13
      Top             =   120
      Width           =   3255
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Caption         =   "OP :"
      Height          =   255
      Left            =   720
      TabIndex        =   12
      Top             =   3000
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Fabrica :"
      Height          =   255
      Left            =   720
      TabIndex        =   11
      Top             =   2640
      Width           =   735
   End
End
Attribute VB_Name = "FrmProduccion_Inspeccion_Reprocesos_Calidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo, Descripcion As String

Private Sub DtpFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then TxtCod_Fabrica.SetFocus
End Sub

Private Sub Form_Load()
    DtpFecha.Value = Date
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
    Dim oo As Object
    Dim sRutaLogo As String, sTitulo As String
    
    
    If OptFecha Then
        strSQL = "AC_SM_PRODUCCION_INSPECCION_REPROCESOS_POR_CALIDAD '" & DtpFecha.Value & "','" & Trim(TxtOP) & "','" & TxtCod_Fabrica & "'"
    Else
        strSQL = "AC_SM_PRODUCCION_SEMANAL_INSPECCION_REPROCESOS_POR_CALIDAD '" & TxtAnio & "','" & TxtSemana & "','" & Trim(TxtOP) & "','" & TxtCod_Fabrica & "'"
    End If
        
    Set oRs = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    
    If oRs.RecordCount = 0 Then
        MsgBox "No se han encontrado datos para la impresión.....", vbExclamation
        Exit Sub
    End If
    
    Set oo = CreateObject("excel.application")
    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo, '') From SEGURIDAD..SEG_EMPRESAS WHERE Cod_Empresa = '" & vemp & "'"
    sRutaLogo = DevuelveCampo(strSQL, cCONNECT)
    
    If OptFecha Then
        oo.Workbooks.Open vRuta & "\rptProd_Inspeccion_Reprocesos_Calidad.XLT"
        oo.Run "reporte", sRutaLogo, oRs, DtpFecha.Value
    Else
        oo.Workbooks.Open vRuta & "\rptProd_Semanal_Inspeccion_Reprocesos_Calidad.XLT"
        oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & TxtAnio & " SEMANA : " & TxtSemana & " -  " & LblRango, TxtCod_Fabrica & " - " & TxtDes_Fabrica, TxtOP
    End If
                
    oo.Visible = True
    oo.displayalerts = False
                
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub



Private Sub OptAnioSemana_Click()
    TxtAnio.SetFocus
    
End Sub



Private Sub OptFecha_Click()
    DtpFecha.SetFocus
    TxtAnio.Text = ""
    TxtSemana.Text = ""
    LblRango = ""
End Sub

Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtSemana.SetFocus
End Sub



Private Sub Busca_Empresa(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Fabrica, nom_Fabrica FROM tg_empresa where Cod_Fabrica like '%" & TxtCod_Fabrica & "%'"
        Case 2: strSQL = "SELECT Cod_Fabrica, nom_fabrica FROM tg_empresa where nom_fabrica like '%" & TxtDes_Fabrica & "%'"
    End Select
    
    TxtCod_Fabrica = "": TxtDes_Fabrica = ""
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Fabrica"
        .CARGAR_DATOS
        Codigo = "": Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("cod_fabrica").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("nom_fabrica").Index)
        End If
        
        If Codigo <> "" Then
            TxtCod_Fabrica = RTrim(Codigo)
            TxtDes_Fabrica = RTrim(Descripcion)
        End If
    End With
    
    TxtOP.SetFocus
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub




Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Empresa 1
End Sub



Private Sub TxtDes_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Empresa 2
End Sub

Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        TxtOP.Text = Format(TxtOP, "00000")
        FunctButt1.SetFocus
    End If
End Sub



Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.TxtSemana.Text) <> "" Then
            Call Me.BUSCA_SEMANA(1)
        Else
            Call Me.BUSCA_SEMANA(2)
        End If
    Else
        Call SoloNumeros(Me.TxtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(Tipo As Integer)
On Error GoTo Fin
Dim iCol As Long
Dim strSQL  As String
Dim rstAux  As New ADODB.Recordset


If Tipo = "1" Then
    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' AND SEMANA = '" & Me.TxtSemana.Text & "' order by Fec_Inicio"
Else
    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' order by Fec_Inicio"
End If
     
     
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
         Codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("SEMANA").Width = 1500
        .DGridLista.Columns("INTERVALO").Width = 3500
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
               
        Me.TxtSemana.Text = Trim(rstAux!SEMANA)
        Me.LblRango.Caption = Trim(rstAux!INTERVALO)
               
         TxtCod_Fabrica.SetFocus
        End If
        
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusquedaGeneral1
    Set frmBusquedaGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Semana "
End Sub



