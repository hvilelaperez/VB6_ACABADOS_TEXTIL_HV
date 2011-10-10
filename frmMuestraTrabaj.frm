VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmMuestraTrabaj 
   Caption         =   "Form1"
   ClientHeight    =   7845
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13905
   LinkTopic       =   "Form1"
   ScaleHeight     =   7845
   ScaleWidth      =   13905
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBackAll 
      BackColor       =   &H8000000D&
      Caption         =   "<<"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   6480
      TabIndex        =   5
      Top             =   4200
      Width           =   675
   End
   Begin VB.CommandButton CmdBack 
      BackColor       =   &H8000000D&
      Caption         =   "<"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   6480
      TabIndex        =   4
      Top             =   3600
      Width           =   675
   End
   Begin VB.CommandButton CmdNextAll 
      BackColor       =   &H8000000D&
      Caption         =   ">>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   6480
      TabIndex        =   3
      Top             =   2400
      Width           =   675
   End
   Begin VB.CommandButton CmdNext 
      BackColor       =   &H8000000D&
      Caption         =   ">"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   6480
      TabIndex        =   2
      Top             =   1800
      Width           =   675
   End
   Begin VB.Frame frLeft 
      Height          =   6855
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtCodDesag 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   915
         TabIndex        =   0
         Text            =   "0"
         Top             =   240
         Width           =   1245
      End
      Begin GridEX20.GridEX gexGrid1 
         Height          =   5955
         Left            =   120
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   720
         Width           =   6165
         _ExtentX        =   10874
         _ExtentY        =   10504
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         BackColorBkg    =   -2147483628
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   3
         Column(1)       =   "frmMuestraTrabaj.frx":0000
         Column(2)       =   "frmMuestraTrabaj.frx":00F4
         Column(3)       =   "frmMuestraTrabaj.frx":01E0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMuestraTrabaj.frx":02AC
         FormatStyle(2)  =   "frmMuestraTrabaj.frx":03E4
         FormatStyle(3)  =   "frmMuestraTrabaj.frx":0494
         FormatStyle(4)  =   "frmMuestraTrabaj.frx":0548
         FormatStyle(5)  =   "frmMuestraTrabaj.frx":0620
         FormatStyle(6)  =   "frmMuestraTrabaj.frx":06D8
         ImageCount      =   0
         PrinterProperties=   "frmMuestraTrabaj.frx":07B8
      End
      Begin VB.Label Label14 
         Caption         =   "Codigo :"
         Height          =   255
         Left            =   165
         TabIndex        =   12
         Top             =   270
         Width           =   675
      End
   End
   Begin VB.Frame frRight 
      Height          =   6855
      Left            =   7320
      TabIndex        =   7
      Top             =   0
      Width           =   6375
      Begin VB.TextBox txtCodAsig 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Text            =   "0"
         Top             =   240
         Width           =   1245
      End
      Begin GridEX20.GridEX gexGrid2 
         Height          =   5955
         Left            =   120
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   720
         Width           =   6165
         _ExtentX        =   10874
         _ExtentY        =   10504
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         BackColorBkg    =   -2147483628
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   3
         Column(1)       =   "frmMuestraTrabaj.frx":0990
         Column(2)       =   "frmMuestraTrabaj.frx":0A84
         Column(3)       =   "frmMuestraTrabaj.frx":0B70
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmMuestraTrabaj.frx":0C3C
         FormatStyle(2)  =   "frmMuestraTrabaj.frx":0D74
         FormatStyle(3)  =   "frmMuestraTrabaj.frx":0E24
         FormatStyle(4)  =   "frmMuestraTrabaj.frx":0ED8
         FormatStyle(5)  =   "frmMuestraTrabaj.frx":0FB0
         FormatStyle(6)  =   "frmMuestraTrabaj.frx":1068
         ImageCount      =   0
         PrinterProperties=   "frmMuestraTrabaj.frx":1148
      End
      Begin VB.Label Label1 
         Caption         =   "Codigo :"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   270
         Width           =   675
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   675
      Left            =   5520
      TabIndex        =   6
      Top             =   7080
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   1191
      Custom          =   $"frmMuestraTrabaj.frx":1320
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1300
      ControlHeigth   =   650
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmMuestraTrabaj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strfecha As String, strCod_Modulo As String
Dim RsGrid1 As ADODB.Recordset
Dim RsGrid2 As ADODB.Recordset
Public sCodSector As String

Public Sub Carga_Grillas()

On Error GoTo hand
Dim SQL As String

If sCodSector = "AC" Then

SQL = "EXEC Ac_Muestra_Ooperarios_asignados_al_modulo_sn '" & strfecha & "','" & strCod_Modulo & "','N'"

Else

SQL = "EXEC Ac_Muestra_Ooperarios_asignados_al_modulo_corte '" & strfecha & "','" & strCod_Modulo & "','N'"

End If

Set RsGrid1 = New ADODB.Recordset
RsGrid1.CursorLocation = adUseClient
Set RsGrid1 = CargarRecordSetDesconectado(SQL, cCONNECT)

Set gexGrid1.ADORecordset = RsGrid1
ConfigurarGrid gexGrid1

If sCodSector = "AC" Then

SQL = "EXEC Ac_Muestra_Ooperarios_asignados_al_modulo_sn '" & strfecha & "','" & strCod_Modulo & "','S'"

Else

SQL = "EXEC Ac_Muestra_Ooperarios_asignados_al_modulo_corte '" & strfecha & "','" & strCod_Modulo & "','S'"

End If

Set RsGrid2 = New ADODB.Recordset
RsGrid12CursorLocation = adUseClient
Set RsGrid2 = CargarRecordSetDesconectado(SQL, cCONNECT)

Set gexGrid2.ADORecordset = RsGrid2
ConfigurarGrid gexGrid2

Exit Sub

Resume

hand:

ErrorHandler Err, "Cargar Grillas Modulos Trabajadores"

End Sub

Private Sub txtCodDesag_KeyPress(KeyAscii As Integer)

If gexGrid1.RowCount > 0 And KeyAscii = 13 Then
  If Not gexGrid1.Find(gexGrid2.Columns("Codigo").Index, jgexContains, txtCodDesag) Or txtCodDesag = "" Then
    MsgBox "Trabajador no se encuentra en la Lista", vbInformation, "AVISO"
    Exit Sub
  End If
  Call CmdNext_Click
  txtCodDesag = ""
End If

End Sub

Private Sub txtCodDesag_Change()
  Call gexGrid1.Find(gexGrid2.Columns("Codigo").Index, jgexContains, txtCodDesag)
End Sub

Private Sub txtCodAsig_Change()
  Call gexGrid2.Find(gexGrid2.Columns("Codigo").Index, jgexContains, txtCodAsig)
End Sub

Private Sub txtCodAsig_KeyPress(KeyAscii As Integer)
If gexGrid2.RowCount > 0 And KeyAscii = 13 Then
  If Not gexGrid2.Find(gexGrid2.Columns("Codigo").Index, jgexContains, txtCodAsig) Or txtCodAsig = "" Then
    MsgBox "Trabajador no se encuentra en la Lista", vbInformation, "AVISO"
    Exit Sub
  End If
  Call CmdBack_Click
  txtCodAsig = ""
End If
End Sub

Sub ConfigurarGrid(mGridEx As GridEx)
  mGridEx.Columns("Cod_Fabrica").Visible = False
  mGridEx.Columns("Tip_Trabajador").Visible = False
  mGridEx.Columns("Cod_Trabajador").Visible = False
  mGridEx.Columns("Codigo").Width = 720
  mGridEx.Columns("Trabajador").Width = 3345
  mGridEx.Columns("Mod_Actual").Width = 420
  mGridEx.Columns("Mod_Actual").Caption = "M Act"
  mGridEx.Columns("Fec_Ingreso").Width = 1020
  mGridEx.Columns("Fec_Ingreso").Caption = "Fec Ingreso"
End Sub


Private Sub CmdBack_Click()
    If gexGrid2.RowCount = 0 Then Exit Sub
    
    RsGrid1.AddNew
    
    RsGrid1.Fields("Cod_Fabrica").Value = gexGrid2.Value(gexGrid2.Columns("Cod_Fabrica").Index)
    RsGrid1.Fields("Tip_Trabajador").Value = gexGrid2.Value(gexGrid2.Columns("Tip_Trabajador").Index)
    RsGrid1.Fields("Cod_Trabajador").Value = gexGrid2.Value(gexGrid2.Columns("Cod_Trabajador").Index)
    RsGrid1.Fields("Codigo").Value = gexGrid2.Value(gexGrid2.Columns("Codigo").Index)
    RsGrid1.Fields("Trabajador").Value = gexGrid2.Value(gexGrid2.Columns("Trabajador").Index)
    RsGrid1.Fields("Mod_Actual").Value = gexGrid2.Value(gexGrid2.Columns("Mod_Actual").Index)
    RsGrid1.Fields("Fec_Ingreso").Value = gexGrid2.Value(gexGrid2.Columns("Fec_Ingreso").Index)
    
    RsGrid1.Update

    RsGrid2.MoveFirst
    Call BuscaCampo(RsGrid2, "Codigo", gexGrid2.Value(gexGrid2.Columns("Codigo").Index))

    RsGrid2.Delete

    Set gexGrid1.ADORecordset = RsGrid1
    ConfigurarGrid gexGrid1
    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2

End Sub

Private Sub CmdNext_Click()

    If gexGrid1.RowCount = 0 Then Exit Sub
   
    RsGrid2.AddNew
    
    RsGrid2.Fields("Cod_Fabrica").Value = gexGrid1.Value(gexGrid1.Columns("Cod_Fabrica").Index)
    RsGrid2.Fields("Tip_Trabajador").Value = gexGrid1.Value(gexGrid1.Columns("Tip_Trabajador").Index)
    RsGrid2.Fields("Cod_Trabajador").Value = gexGrid1.Value(gexGrid1.Columns("Cod_Trabajador").Index)
    RsGrid2.Fields("Codigo").Value = gexGrid1.Value(gexGrid1.Columns("Codigo").Index)
    RsGrid2.Fields("Trabajador").Value = gexGrid1.Value(gexGrid1.Columns("Trabajador").Index)
    RsGrid2.Fields("Mod_Actual").Value = gexGrid1.Value(gexGrid1.Columns("Mod_Actual").Index)
    RsGrid2.Fields("Fec_Ingreso").Value = gexGrid1.Value(gexGrid1.Columns("Fec_Ingreso").Index)
    
    RsGrid2.Update

    RsGrid1.MoveFirst
    Call BuscaCampo(RsGrid1, "Codigo", gexGrid1.Value(gexGrid1.Columns("Codigo").Index))

    RsGrid1.Delete

    Set gexGrid1.ADORecordset = RsGrid1
    ConfigurarGrid gexGrid1
    Set gexGrid2.ADORecordset = RsGrid2
    ConfigurarGrid gexGrid2
    
End Sub


Private Sub CmdNextAll_Click()
Dim i As Integer

If gexGrid1.RowCount > 0 Then
    gexGrid2.Redraw = False
    gexGrid1.Redraw = False
    gexGrid1.MoveFirst

    For i = 1 To gexGrid1.RowCount
        CmdNext_Click
    Next


    gexGrid2.Redraw = True
    gexGrid1.Redraw = True

End If
End Sub


Private Sub cmdBackAll_Click()
Dim i As Integer

    If gexGrid2.RowCount > 0 Then
        VB.Screen.MousePointer = 11
        gexGrid2.Redraw = False
        gexGrid1.Redraw = False
        gexGrid2.MoveFirst

        For i = 1 To gexGrid2.RowCount
            CmdBack_Click
        Next


        gexGrid2.Redraw = True
        gexGrid1.Redraw = True

        VB.Screen.MousePointer = 0
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName

Case Is = "GRABAR"
  If MsgBox("Esta Seguro de Grabar es informacion", vbYesNo, "IMPORTANTE") = vbYes Then
    If GRABAR Then Unload Me
  End If
Case Is = "CANCELAR"
  Unload Me
End Select
End Sub


Private Function GRABAR() As Boolean

On Error GoTo hand

Dim SQL As String
Dim i As Integer
Dim cn As New ADODB.Connection

cn.Open cCONNECT


cn.BeginTrans


  If sCodSector = "AC" Then
  
  SQL = "Tg_Del_Operario_Asignacion_Modulos '" & strfecha & "','" & strCod_Modulo & "'"
  Else
   
  SQL = "Tg_Del_Operario_Asignacion_Modulos_Corte '" & strfecha & "','" & strCod_Modulo & "'"
  End If
  
  cn.Execute SQL

gexGrid2.Redraw = False
gexGrid2.MoveFirst

For i = 1 To gexGrid2.RowCount

  If sCodSector = "AC" Then
  SQL = "Tg_Up_Man_Operario_Asignacion_Modulos '" & gexGrid2.Value(gexGrid2.Columns("Cod_Fabrica").Index) & "','" _
        & gexGrid2.Value(gexGrid2.Columns("Tip_Trabajador").Index) & "','" & gexGrid2.Value(gexGrid2.Columns("Cod_Trabajador").Index) & "','" _
        & strfecha & "','" & strCod_Modulo & "'"
  Else
    SQL = "Tg_Up_Man_Operario_Asignacion_Modulos_Corte '" & gexGrid2.Value(gexGrid2.Columns("Cod_Fabrica").Index) & "','" _
        & gexGrid2.Value(gexGrid2.Columns("Tip_Trabajador").Index) & "','" & gexGrid2.Value(gexGrid2.Columns("Cod_Trabajador").Index) & "','" _
        & strfecha & "','" & strCod_Modulo & "'"
  End If
   
  cn.Execute SQL
  
  gexGrid2.MoveNext
  
Next

cn.CommitTrans

GRABAR = True

Exit Function
Resume
hand:

cn.RollbackTrans

gexGrid2.Redraw = True

GRABAR = False

errores Err.Number


End Function

