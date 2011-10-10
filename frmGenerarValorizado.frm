VERSION 5.00
Begin VB.Form frmGenerarValorizado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Generar Valorizado  "
   ClientHeight    =   1470
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6930
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1470
   ScaleWidth      =   6930
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   5640
      TabIndex        =   9
      Top             =   240
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5295
      Begin VB.ComboBox cboArea 
         Height          =   315
         Left            =   3240
         TabIndex        =   8
         Top             =   240
         Width           =   1815
      End
      Begin VB.TextBox txtHasta 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txtDesde 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   720
         Width           =   1095
      End
      Begin VB.TextBox txtSemana 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1080
         MaxLength       =   2
         TabIndex        =   5
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label4 
         Caption         =   "Hasta"
         Height          =   255
         Left            =   2520
         TabIndex        =   4
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Desde"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label2 
         Caption         =   "Area"
         Height          =   255
         Left            =   2520
         TabIndex        =   2
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Semana"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmGenerarValorizado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim rs As ADODB.Recordset
    Dim oo As Object
    Dim Ruta As String

    Public oParent As Object
    Public dTipoCambio As Double
    Public dValorMinuto As Double

Private Sub cmdImprimir_Click()
On Error GoTo hand

    If Len(Trim(txtSemana)) = 0 Then
        MsgBox "Ingrese Nº Semana", vbCritical + vbOKOnly, "Sistema"
        txtSemana.SetFocus
        Exit Sub
    End If

    If cboArea.ListIndex = -1 Then
        MsgBox "Seleccione Area", vbCritical + vbOKOnly, "Sistema"
        cboArea.SetFocus
        Exit Sub
    End If

    Ruta = vRuta & "\rptIncidenciasCorte_Valorizado.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False

    oo.Run "Reporte", CInt(txtSemana), cboArea, dTipoCambio, dValorMinuto, cCONNECT
    Set oo = Nothing
    Screen.MousePointer = 0

    Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler err, "Reporte"
    Set oo = Nothing

End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Len(Trim(txtSemana)) > 0 Then
        cboArea.Clear

        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseClient
        
        rs.Open "exec usp_get_Responsable_Incidencia " & CInt(txtSemana) & "", cCONNECT, adOpenKeyset, adLockPessimistic
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                cboArea.AddItem Trim(rs.Fields(0))

                rs.MoveNext
            Loop
            cboArea.ListIndex = 0
        End If

        txtDesde = ""
        txtHasta = ""

        If rs.State = adStateOpen Then rs.Close
        rs.Open "exec usp_Get_Semana_Desde_Hasta " & CInt(txtSemana) & "", cCONNECT, adOpenKeyset, adLockPessimistic
        If rs.RecordCount > 0 Then
            txtDesde = rs.Fields(0)
            txtHasta = rs.Fields(1)
        End If
        Set rs = Nothing

    Else
        If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8) Then KeyAscii = 0
    End If
End Sub
