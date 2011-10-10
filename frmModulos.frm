VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.ocx"
Begin VB.Form frmModulos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Módulos"
   ClientHeight    =   3225
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   2535
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   2535
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grid 
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   5318
      _Version        =   393216
      FixedCols       =   0
      FocusRect       =   0
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "frmModulos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim rs As New ADODB.Recordset
    Public oParent As Object

Private Sub Form_Load()
    grid.FormatString = "|MODULOS"
    
    grid.ColWidth(0) = 0
    
    grid.ColWidth(1) = 1700
    grid.ColAlignmentFixed(1) = flexAlignCenterCenter
    grid.ColAlignment(1) = flexAlignLeftCenter

    LlenarGrid
End Sub

Private Sub LlenarGrid()
    grid.Rows = 2
    grid.TextMatrix(1, 0) = ""
    grid.TextMatrix(1, 1) = ""

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    If rs.State = adStateOpen Then rs.Close
    rs.Open "exec usp_get_Modulo_Acabados", cCONNECT, adOpenKeyset, adLockPessimistic
    
    If rs.State = adStateOpen Then
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                grid.TextMatrix(grid.Rows - 1, 0) = rs.Fields(0)
                grid.TextMatrix(grid.Rows - 1, 1) = rs.Fields(1)

                rs.MoveNext
                If Not rs.EOF Then grid.Rows = grid.Rows + 1
            Loop
        End If
    End If
    Set rs = Nothing
End Sub

Private Sub grid_DblClick()
    oParent.sCodigoModulo = ""
    If grid.TextMatrix(grid.Row, 0) <> "" Then
        oParent.sCodigoModulo = grid.TextMatrix(grid.Row, 0)
        oParent.smodulo = grid.TextMatrix(grid.Row, 1)
        Unload Me
    End If
End Sub

Private Sub grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And grid.TextMatrix(grid.Row, 0) <> "" Then grid_DblClick
End Sub
