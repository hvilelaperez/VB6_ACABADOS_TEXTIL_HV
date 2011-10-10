VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmMantModulos 
   Caption         =   "Mantenimiento Modulos"
   ClientHeight    =   6045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7650
   LinkTopic       =   "Form1"
   ScaleHeight     =   6045
   ScaleWidth      =   7650
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraDatos 
      Caption         =   "Datos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1200
      Left            =   0
      TabIndex        =   2
      Top             =   4080
      Width           =   7545
      Begin VB.TextBox txtCod_Modulo 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1320
         MaxLength       =   3
         TabIndex        =   4
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtDes_Modulo 
         Height          =   285
         Left            =   1320
         MaxLength       =   50
         TabIndex        =   3
         Top             =   720
         Width           =   3495
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Codigo :"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   285
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion :"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   765
         Width           =   930
      End
   End
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4005
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7560
      Begin GridEX20.GridEX gexLista 
         Height          =   3615
         Left            =   120
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   7350
         _ExtentX        =   12965
         _ExtentY        =   6376
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmMantModulos.frx":0000
         FormatStyle(2)  =   "frmMantModulos.frx":0138
         FormatStyle(3)  =   "frmMantModulos.frx":01E8
         FormatStyle(4)  =   "frmMantModulos.frx":029C
         FormatStyle(5)  =   "frmMantModulos.frx":0374
         FormatStyle(6)  =   "frmMantModulos.frx":042C
         FormatStyle(7)  =   "frmMantModulos.frx":050C
         ImageCount      =   0
         PrinterProperties=   "frmMantModulos.frx":052C
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   0
      TabIndex        =   7
      Top             =   5400
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"frmMantModulos.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantModulos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSql As String, sTipo As String
Public sCodSector As String

Public Sub HABILITA_DATOS()
  If sTipo <> "U" Then
    txtCod_Modulo.Enabled = True
  End If
  txtDes_Modulo.Enabled = True
End Sub

Public Sub INHABILITA_DATOS()
  txtCod_Modulo.Enabled = False
  txtDes_Modulo.Enabled = False
End Sub

Sub CARGA_GRID()

If sCodSector = "AC" Then
strSql = "Ac_Up_Modulos_Produccion 'V'"
Else

 strSql = "co_Up_Modulos_Produccion 'V'"

End If

    

    Set gexLista.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    SetGeneralGridEX gexLista, 0, 1
    
    Call Configurar_Grid
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Public Sub CARGA_DATOS()
  If Me.gexLista.RowCount > 0 Then
      txtCod_Modulo.Text = gexLista.Value(gexLista.Columns("Cod_Modulo").Index)
      txtDes_Modulo.Text = gexLista.Value(gexLista.Columns("Descripcion").Index)
  Else
      Call LIMPIA_DATOS
  End If
End Sub

Public Sub LIMPIA_DATOS()
  txtCod_Modulo.Text = ""
  txtDes_Modulo.Text = ""
End Sub

Sub SALVAR_DATOS()

Dim Con As New ADODB.Connection
Dim rs As New ADODB.Recordset
On Error GoTo Salvar_DatosErr

Con.ConnectionString = cCONNECT
Con.Open

If sCodSector = "AC" Then

strSql = "Ac_Up_Modulos_Produccion '" & sTipo & "','" & txtCod_Modulo.Text & "','" & txtDes_Modulo.Text & "'"
Else
strSql = "Co_Up_Modulos_Produccion '" & sTipo & "','" & txtCod_Modulo.Text & "','" & txtDes_Modulo.Text & "'"
      
        
End If

Con.Execute strSql

Exit Sub
    
Salvar_DatosErr:

    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub Form_Load()
 Call INHABILITA_DATOS
 CARGA_GRID
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)

Select Case ActionName
    Case "ADICIONAR"
        sTipo = "I"
        Call LIMPIA_DATOS
        Call HABILITA_DATOS
        txtCod_Modulo.SetFocus
        HabilitaMant Me.FunctButt1, "GRABAR/DESHACER"
    Case "MODIFICAR"
        If gexLista.RowCount = 0 Then Exit Sub
        sTipo = "U"
        Call HABILITA_DATOS
        txtDes_Modulo.SetFocus
        HabilitaMant Me.FunctButt1, "GRABAR/DESHACER"
    Case "ELIMINAR"
    
        If gexLista.RowCount = 0 Then Exit Sub
         
        If MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbYesNo, "Mensaje") = vbYes Then
          sTipo = "D"
          Call SALVAR_DATOS
          Call CARGA_GRID
          sTipo = ""
        End If
    Case "GRABAR"
      Call SALVAR_DATOS
      Call CARGA_GRID
      Call INHABILITA_DATOS
      HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
      sTipo = ""
    Case "DESHACER"
        Call LIMPIA_DATOS
        Call CARGA_DATOS
        Call INHABILITA_DATOS
        HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
        sTipo = ""
     Case "SALIR"
        Unload Me
End Select
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Call Me.CARGA_DATOS
End Sub

Public Sub Configurar_Grid()
  gexLista.Columns("Cod_Modulo").Width = 990
  gexLista.Columns("Cod_Modulo").Caption = "Codigo"
  gexLista.Columns("Descripcion").Width = 5865
End Sub

Private Sub txtCod_Modulo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub txtDes_Modulo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

