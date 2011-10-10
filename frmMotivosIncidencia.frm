VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.ocx"
Begin VB.Form frmMotivosIncidencia 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Motivos de Incidencia"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   7005
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Height          =   900
      Left            =   1440
      TabIndex        =   4
      Top             =   6000
      Width           =   3735
      Begin FunctionsButtons.FunctButt fBotonera 
         Height          =   525
         Left            =   195
         TabIndex        =   5
         Top             =   195
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   926
         Custom          =   $"frmMotivosIncidencia.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   500
         ControlSeparator=   100
      End
   End
   Begin VB.ComboBox cboBuscar 
      Height          =   315
      Left            =   1440
      TabIndex        =   3
      Top             =   240
      Width           =   1575
   End
   Begin VB.TextBox txtBuscar 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3240
      TabIndex        =   0
      Top             =   240
      Width           =   3495
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grid 
      Height          =   5055
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   8916
      _Version        =   393216
      Cols            =   3
      FixedCols       =   0
      FocusRect       =   0
      SelectionMode   =   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   3
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Buscar por:"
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
      TabIndex        =   2
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "frmMotivosIncidencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Dim rs As New ADODB.Recordset
    Public oParent As Object

    Public iHecho As Integer

Private Sub LlenarGrid( _
    ByVal opcion As Integer, _
    ByVal Responsable As String, _
    ByVal motivo As String _
    )
    
    grid.Rows = 2
    grid.TextMatrix(1, 0) = ""
    grid.TextMatrix(1, 1) = ""
    grid.TextMatrix(1, 2) = ""

    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient

    If rs.State = adStateOpen Then rs.Close
    rs.Open "exec usp_get_Motivos_Incidencia_Acabados " & opcion & ",'" & Responsable & "','" & motivo & "'", cCONNECT, adOpenKeyset, adLockPessimistic

    If rs.State = adStateOpen Then
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                grid.TextMatrix(grid.Rows - 1, 0) = rs.Fields(0)
                grid.TextMatrix(grid.Rows - 1, 1) = rs.Fields(1)
                grid.TextMatrix(grid.Rows - 1, 2) = rs.Fields(2)

                rs.MoveNext
                If Not rs.EOF Then grid.Rows = grid.Rows + 1
            Loop
        End If
    End If
    Set rs = Nothing
End Sub

Private Sub cboBuscar_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Mantenimiento_Incidencias( _
    ByVal iAccion As Integer _
    )

    Dim frmMantMotInci As New frmMantMotivosIncidencia
    With frmMantMotInci
        Set .oParent = Me
        .iAccion = iAccion

        If iAccion = 0 Then
            .sCodigo = Trim(grid.TextMatrix(grid.Row, 0))
            .sResponsable = Trim(grid.TextMatrix(grid.Row, 1))
            .sMotivo = Trim(grid.TextMatrix(grid.Row, 2))
            .iIndexCombo = CInt(Mid(Trim(grid.TextMatrix(grid.Row, 0)), 2, 2))
        Else
            .sCodigo = ""
            .sResponsable = ""
            .sMotivo = ""
        End If

        iHecho = 0
        .Show 1

        If iHecho = 1 Then
            txtBuscar_Change
            MsgBox "Procesado con éxito", vbInformation + vbOKOnly, "Sistema"
        End If
    End With
End Sub

Private Sub fBotonera_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "NUEVO"
            Mantenimiento_Incidencias 1
        Case "EDITAR"
            Mantenimiento_Incidencias 0
        Case "ELIMINAR"
            If MsgBox("Esta acción NO se puede deshacer, ¿ Seguro de Eliminar el Motivo de Código " & Trim(grid.TextMatrix(grid.Row, 0)) & " ?", vbYesNo + vbQuestion + vbDefaultButton2, "Sistema") = vbYes Then
                ExecuteSQL cCONNECT, "exec usp_Mant_Motivos_Incidencias_Corte 2,'" & Trim(grid.TextMatrix(grid.Row, 0)) & "','',''"
                txtBuscar_Change
                MsgBox "Procesado con éxito", vbInformation + vbOKOnly, "Sistema"
            End If
    End Select
End Sub

Private Sub Form_Load()
    grid.FormatString = "CODIGO|RESPONSABLE|MOTIVO"

    grid.ColWidth(0) = 950
    grid.ColAlignmentFixed(0) = flexAlignCenterCenter
    grid.ColAlignment(0) = flexAlignLeftCenter

    grid.ColWidth(1) = 2000
    grid.ColAlignmentFixed(1) = flexAlignCenterCenter
    grid.ColAlignment(1) = flexAlignLeftCenter

    grid.ColWidth(2) = 3100
    grid.ColAlignmentFixed(2) = flexAlignCenterCenter
    grid.ColAlignment(2) = flexAlignLeftCenter

    cboBuscar.AddItem "Responsable"
    cboBuscar.AddItem "Motivo"
    cboBuscar.ListIndex = 0

    LlenarGrid 0, "", ""

    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    fBotonera.FunctionsUser = sSeguridad
End Sub

Private Sub grid_DblClick()
    oParent.sCodigoIncidencia = ""
    oParent.sResponsableIncidencia = ""
    oParent.sMotivoIncidencia = ""

    If grid.TextMatrix(grid.Row, 0) <> "" Then
        oParent.sCodigoIncidencia = Trim(grid.TextMatrix(grid.Row, 0))
        oParent.sResponsableIncidencia = Trim(grid.TextMatrix(grid.Row, 1))
        oParent.sMotivoIncidencia = Trim(grid.TextMatrix(grid.Row, 2))
        Unload Me
    End If
End Sub

Private Sub grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And grid.TextMatrix(grid.Row, 0) <> "" Then grid_DblClick
End Sub

Private Sub txtBuscar_Change()
    If Len(Trim(txtBuscar)) = 0 Then
        LlenarGrid 0, Trim(txtBuscar), Trim(txtBuscar)
    Else
        LlenarGrid cboBuscar.ListIndex + 1, Trim(txtBuscar), Trim(txtBuscar)
    End If
End Sub

Private Sub txtBuscar_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub
