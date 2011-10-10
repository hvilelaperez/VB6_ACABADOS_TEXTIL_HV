VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmProd_Semanal_Inspeccion 
   Caption         =   "Producción Semanal Inspeccion"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   3045
   ScaleWidth      =   6585
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtFecha 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      Height          =   315
      Left            =   1800
      TabIndex        =   9
      Top             =   960
      Width           =   4455
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2160
      TabIndex        =   8
      Top             =   2400
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmProd_Semanal_Inspeccion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Seleccionar  Opción a Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   5
      Top             =   1440
      Width           =   5895
      Begin VB.OptionButton OptEstilo 
         Caption         =   "Estilo"
         Height          =   375
         Left            =   1440
         TabIndex        =   7
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton OptOP 
         Caption         =   "OP"
         Height          =   375
         Left            =   480
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.TextBox TxtSemana 
      Height          =   315
      Left            =   1080
      TabIndex        =   4
      Top             =   960
      Width           =   735
   End
   Begin VB.TextBox TxtAnio 
      Height          =   285
      Left            =   1080
      TabIndex        =   0
      Top             =   600
      Width           =   735
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   0
      Top             =   0
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Caption         =   "Producción Semanal de Inspección"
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
      Left            =   1560
      TabIndex        =   3
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label2 
      Caption         =   "Semana :"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Año :"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   495
   End
End
Attribute VB_Name = "FrmProd_Semanal_Inspeccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public codigo, Descripcion As String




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
    Dim OPCION As String
    
    
    If OptOP Then
        OPCION = "1"
    Else
        OPCION = "2"
    End If
    
    strSQL = "AC_MUESTRA_PRODUCCION_INSPECCION '" & TxtAnio & "','" & TxtSemana & "','" & OPCION & "'"
  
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
    If OptOP Then
        oo.Workbooks.Open vRuta & "\rptProd_Semanal_Inspeccion_1.XLT"
    Else
        oo.Workbooks.Open vRuta & "\rptProd_Semanal_Inspeccion_2.XLT"
    End If
    oo.Visible = True
    oo.displayalerts = False
    
    oo.Run "reporte", sRutaLogo, oRs, "AÑO : " & TxtAnio & "    SEMANA : " & TxtSemana & "       - " & TxtFecha
    
    Set oo = Nothing
    Exit Sub

SALTO_ERROR:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub


Private Sub TxtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtSemana.SetFocus
End Sub

Private Sub TxtSemana_KeyPress(KeyAscii As Integer)
 TxtFecha.Text = ""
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

Public Sub BUSCA_SEMANA(tipo As Integer)
On Error GoTo Fin
Dim iCol As Long
Dim strSQL  As String
Dim rstAux  As New ADODB.Recordset


If tipo = "1" Then
    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' AND SEMANA = '" & Me.TxtSemana.Text & "' order by Fec_Inicio"
Else
    strSQL = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.TxtAnio.Text & "' order by Fec_Inicio"
End If
     
     
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
         codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("SEMANA").Width = 1500
        .DGridLista.Columns("INTERVALO").Width = 3500
        
        If rstAux.RecordCount > 1 Then .Show vbModal
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
               
        Me.TxtSemana.Text = Trim(rstAux!semana)
        Me.TxtFecha.Text = Trim(rstAux!INTERVALO)
       
         ''txtCodFamilia.SetFocus
         FunctButt1.SetFocus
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
