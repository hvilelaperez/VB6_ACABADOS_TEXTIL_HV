VERSION 5.00
Begin VB.Form frmValidar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Validar Incidencia"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6780
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   6780
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "Grabar"
      Height          =   375
      Left            =   5760
      TabIndex        =   9
      Top             =   1680
      Width           =   855
   End
   Begin VB.TextBox txtObservacion 
      Appearance      =   0  'Flat
      Height          =   1095
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   8
      Top             =   1680
      Width           =   5415
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   6495
      Begin VB.TextBox txtCodigoAuditor 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   960
         TabIndex        =   0
         Top             =   240
         Width           =   1335
      End
      Begin VB.TextBox txtAuditor 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2400
         TabIndex        =   4
         Top             =   240
         Width           =   3855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Auditor"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   6495
      Begin VB.OptionButton optObservado 
         Caption         =   "  Observado"
         Height          =   255
         Left            =   3720
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optAprobado 
         Caption         =   "  Aprobado"
         Height          =   255
         Left            =   960
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Observación"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   1440
      Width           =   975
   End
End
Attribute VB_Name = "frmValidar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCodigoAuditor As String
Public sAuditor As String
Public sNIncidencia As String
Public oParent As Object
Public Codigo As String
Public Descripcion As String

Private Sub cmdGrabar_Click()
    If Len(txtCodigoAuditor) = 0 Then
        MsgBox "Seleccione Auditor", vbCritical + vbOKOnly, "Sistema"
        txtCodigoAuditor.SetFocus
        Exit Sub
    End If

    If optAprobado.Value = False And optObservado.Value = False Then
        MsgBox "Seleccione Estado", vbCritical + vbOKOnly, "Sistema"
        Exit Sub
    End If

    If optObservado.Value = True And Len(Trim(txtObservacion)) = 0 Then
        MsgBox "Ingrese Observación", vbCritical + vbOKOnly, "Sistema"
        txtObservacion.SetFocus
        Exit Sub
    End If

    ExecuteSQL cCONNECT, "exec usp_Incidencias_Acabados_Validacion " & CDbl(sNIncidencia) & ",'" & txtCodigoAuditor & "'," & IIf(optAprobado.Value = True, 1, 0) & ",'" & txtObservacion & "'"
    MsgBox "Validación registrada con éxito", vbOKOnly + vbInformation, "Sistema"
    Unload Me

End Sub

Private Sub optAprobado_Click()
    If optAprobado.Value = True Then
        txtObservacion = ""
        txtObservacion.Enabled = False
    End If
End Sub

Private Sub optObservado_Click()
    If optObservado.Value = True Then
        txtObservacion = ""
        txtObservacion.Enabled = True
    End If
End Sub

Private Sub txtAuditor_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        Dim frmLAV As New frmListaAuditorValidacion
'        Set frmLAV.oParent = Me
'        frmLAV.sTipo = "CA"
'        sCodigoAuditor = ""
'        sAuditor = ""
'        frmLAV.Show 1
'
'        If Len(Trim(sCodigoAuditor)) > 0 Then
'            txtCodigoAuditor = sCodigoAuditor
'            txtAuditor = sAuditor
'        End If
'    Else
'        KeyAscii = 0
'    End If
End Sub

Private Sub txtCodigoAuditor_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        BuscaAuditor 1
        SendKeys "{TAB}"
    End If
'    KeyAscii = Asc(UCase(Chr(KeyAscii)))
'    txtAuditor = ""
'    If KeyAscii = 13 And Len(Trim(txtCodigoAuditor)) > 0 Then txtAuditor = Datos_Trabajador(txtCodigoAuditor)
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Function Datos_Trabajador(ByVal Codigo As String) As String
    Datos_Trabajador = ""
    Set Rs = New ADODB.Recordset
    Rs.CursorLocation = adUseClient

    If Rs.State = adStateOpen Then Rs.Close
    Rs.Open "exec usp_get_Datos_trabajador_Codigo 'CA','" & Codigo & "'", cCONNECT, adOpenKeyset, adLockPessimistic

    If Rs.RecordCount > 0 Then Datos_Trabajador = Rs.Fields(0)
    Set Rs = Nothing
End Function

Sub BuscaAuditor(opcion As Integer)
    Dim oTipo As New frmBusqGeneral, Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    STRsql = "SELECT (ltrim(rtrim(Tip_Trabajador)) + Cod_Trabajador) AS Codigo, upper(ltrim(rtrim(Apellido_Paterno)) + ' ' + ltrim(rtrim(Apellido_Materno)) + ' ' + ltrim(rtrim(Nombre_Trabajador))) As Nombre " & _
            "FROM ASISTENCIA..tg_operario WHERE Cod_CenCost in('010725040') and cod_ocupacion in ('443','493') and Fec_Cese IS NULL "
    
    Select Case opcion
        Case 1: STRsql = STRsql & " and Cod_Trabajador LIKE '%" & txtCodigoAuditor & "%'"
    End Select
    
    oTipo.sQuery = STRsql
    oTipo.Caption = "Buscar Auditor"
    oTipo.CARGAR_DATOS
    
    oTipo.gexList.Columns("Codigo").width = 1000
    oTipo.gexList.Columns("Nombre").width = 5000
    
    If oTipo.gexList.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.gexList.Value(oTipo.gexList.Columns("Codigo").Index)
        Descripcion = oTipo.gexList.Value(oTipo.gexList.Columns("Nombre").Index)
    End If
    
    txtCodigoAuditor.Text = Codigo
    txtAuditor.Text = Descripcion
    
    Codigo = "": Descripcion = ""
    
    Unload oTipo
    Set oTipo = Nothing
    Set Rs = Nothing
End Sub
