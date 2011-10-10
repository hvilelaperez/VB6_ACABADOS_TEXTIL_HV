VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBusqGeneral 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Seleccionar"
   ClientHeight    =   4380
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6285
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4380
   ScaleWidth      =   6285
   StartUpPosition =   2  'CenterScreen
   Tag             =   "Select"
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   4800
      Picture         =   "frmBusqGeneral.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "&Cancel"
      Top             =   3720
      Width           =   1185
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   3480
      Picture         =   "frmBusqGeneral.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "&OK"
      Top             =   3720
      Width           =   1185
   End
   Begin GridEX20.GridEX gexList 
      Height          =   3615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6060
      _ExtentX        =   10689
      _ExtentY        =   6376
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      RecordNavigator =   -1  'True
      RecordNavigatorString=   "Registro:|de"
      HoldSortSettings=   -1  'True
      GridLineStyle   =   2
      ColumnAutoResize=   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      Options         =   8
      RecordsetType   =   1
      GroupByBoxInfoText=   ""
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      ImageCount      =   3
      ImagePicture1   =   "frmBusqGeneral.frx":0614
      ImagePicture2   =   "frmBusqGeneral.frx":0726
      ImagePicture3   =   "frmBusqGeneral.frx":0A40
      RowHeaders      =   -1  'True
      DataMode        =   1
      HeaderFontName  =   "Tahoma"
      FontName        =   "Tahoma"
      GridLines       =   1
      BackColorBkg    =   -2147483624
      ColumnHeaderHeight=   285
      SortKeysCount   =   1
      SortKey(1)      =   "frmBusqGeneral.frx":0D5A
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmBusqGeneral.frx":0DC2
      FormatStyle(2)  =   "frmBusqGeneral.frx":0EA2
      FormatStyle(3)  =   "frmBusqGeneral.frx":0FCA
      FormatStyle(4)  =   "frmBusqGeneral.frx":107A
      FormatStyle(5)  =   "frmBusqGeneral.frx":112E
      FormatStyle(6)  =   "frmBusqGeneral.frx":1206
      ImageCount      =   3
      ImagePicture(1) =   "frmBusqGeneral.frx":12BE
      ImagePicture(2) =   "frmBusqGeneral.frx":13D0
      ImagePicture(3) =   "frmBusqGeneral.frx":16EA
      PrinterProperties=   "frmBusqGeneral.frx":1A04
   End
End
Attribute VB_Name = "frmBusqGeneral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public oParent As Object
Public sQuery As String
Dim Rs_Carga As New ADODB.Recordset
Public Codigo As String
Public Descripcion As String
Sub CARGAR_DATOS()
On Error GoTo Cargar_DatosErr
Rs_Carga.ActiveConnection = cCONNECT
Rs_Carga.CursorType = adOpenStatic
Rs_Carga.CursorLocation = adUseClient
Rs_Carga.LockType = adLockReadOnly
Rs_Carga.Open sQuery
Set gexList.ADORecordset = Rs_Carga
ConfiguraGrid
Exit Sub
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler Err, "Cargar_Datos"
End Sub

Sub ConfiguraGrid()
    gexList.Columns(1).Width = 1000
    gexList.Columns(2).Width = 3000
    
    gexList.SortKeys.Add 1, jgexSortAscending
End Sub
Sub CARGAR_DATOS1()
On Error GoTo Cargar_DatosErr
Rs_Carga.ActiveConnection = cCONNECT
Rs_Carga.CursorType = adOpenStatic
Rs_Carga.CursorLocation = adUseClient
Rs_Carga.LockType = adLockReadOnly
Rs_Carga.Open sQuery
Set gexList.ADORecordset = Rs_Carga
ConfiguraGrid1
Exit Sub
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler Err, "Cargar_Datos"
End Sub

Sub ConfiguraGrid1()
    gexList.Columns(1).Width = 1000
    'gexList.Columns(2).Width = 3000
    
    gexList.SortKeys.Add 1, jgexSortAscending
End Sub

'Private Sub DGridlista_DblClick()
'If Not Rs_Carga.EOF And Not Rs_Carga.BOF Then
'    With oParent
'        .Codigo = Rs_Carga(0)
'        .Descripcion = Rs_Carga(1)
'    End With
'End If
'Unload Me
'End Sub

'Private Sub DGridLista_KeyDown(KeyCode As Integer, Shift As Integer)
'If KeyCode = 13 Then DGridlista_DblClick
'End Sub


'Private Sub DGridlista_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
'If DGridLista.RowContaining(y) >= 1 And DGridLista.RowContaining(y) <= Rs_Carga.RecordCount Then
'    DGridLista.Bookmark = DGridLista.RowBookmark(DGridLista.RowContaining(y))
'End If
'End Sub
'Private Sub Form_Load()
'Call FormSet(Me)
'FormateaGrid DGridLista
'DGridLista.Columns(1).Width = 1500
'End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set Rs_Carga = Nothing
End Sub
Private Sub cmdAceptar_Click()
    gexList_DblClick
End Sub
Private Sub cmdCancelar_Click()
    With oParent
        .Codigo = ""
        .Descripcion = ""
    End With
Unload Me
End Sub

Private Sub gexList_DblClick()
If gexList.RowCount > 0 Then
    With oParent
        .Codigo = gexList.Value(1)
        .Descripcion = gexList.Value(2)
    End With
End If
Unload Me

End Sub

Private Sub gexList_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then gexList_DblClick
End Sub

