VERSION 5.00
Begin VB.Form frmMantMotivosIncidencia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Mantenimiento Motivos Incidencia"
   ClientHeight    =   1200
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6105
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1200
   ScaleWidth      =   6105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGrabar 
      Caption         =   "Grabar"
      Height          =   375
      Left            =   4920
      TabIndex        =   4
      Top             =   240
      Width           =   975
   End
   Begin VB.TextBox txtMotivo 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   1560
      MaxLength       =   30
      TabIndex        =   3
      Top             =   720
      Width           =   4335
   End
   Begin VB.ComboBox cboResponsable 
      Height          =   315
      Left            =   1560
      TabIndex        =   2
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo"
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
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Responsable"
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
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmMantMotivosIncidencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim rs As New ADODB.Recordset

    Public oParent As Object
    Public iAccion As Integer

    Public sCodigo As String
    Public sResponsable As String
    Public sMotivo As String

    Public iIndexCombo As Integer

Private Sub cboResponsable_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMotivo.SetFocus
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cmdGrabar_Click()
    If Len(Trim(cboResponsable)) = 0 Then
        MsgBox "Seleccione Responsable", vbCritical + vbOKOnly, "Sistema"
        cboResponsable.SetFocus
        Exit Sub
    End If

    If Len(Trim(txtMotivo)) = 0 Then
        MsgBox "Ingrese Motivo", vbCritical + vbOKOnly, "Sistema"
        txtMotivo.SetFocus
        Exit Sub
    End If

    ExecuteSQL cCONNECT, "exec usp_Mant_Motivos_Incidencias_Corte " & iAccion & ",'" & IIf(iAccion = 1, CStr(cboResponsable.ListIndex), sCodigo) & "','" & cboResponsable & "','" & txtMotivo & "'"
    oParent.iHecho = 1
    Unload Me
End Sub

Private Sub Form_Load()
    LlenarCombo

    If Len(Trim(sCodigo)) > 0 Then
        txtMotivo = sMotivo
        cboResponsable.ListIndex = iIndexCombo
    Else
        cboResponsable.ListIndex = 0
        txtMotivo = ""
    End If
End Sub

Private Sub txtMotivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdGrabar.SetFocus
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub LlenarCombo()
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient

    If rs.State = adStateOpen Then rs.Close
    rs.Open "exec usp_List_Responsables_Acabados", cCONNECT, adOpenKeyset, adLockPessimistic

    If rs.State = adStateOpen Then
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                cboResponsable.AddItem Trim(rs.Fields(1))

                rs.MoveNext
            Loop
        End If
    End If
    Set rs = Nothing
End Sub
