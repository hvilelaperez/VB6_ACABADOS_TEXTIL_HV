VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmBusquedaGeneral4 
   Caption         =   "Busqueda"
   ClientHeight    =   4980
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7230
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   7230
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX DGridLista 
      Height          =   3990
      Left            =   90
      TabIndex        =   2
      Top             =   300
      Width           =   6960
      _ExtentX        =   12277
      _ExtentY        =   7038
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmBusquedaGeneral4.frx":0000
      Column(2)       =   "frmBusquedaGeneral4.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmBusquedaGeneral4.frx":016C
      FormatStyle(2)  =   "frmBusquedaGeneral4.frx":02A4
      FormatStyle(3)  =   "frmBusquedaGeneral4.frx":0354
      FormatStyle(4)  =   "frmBusquedaGeneral4.frx":0408
      FormatStyle(5)  =   "frmBusquedaGeneral4.frx":04E0
      FormatStyle(6)  =   "frmBusquedaGeneral4.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmBusquedaGeneral4.frx":0678
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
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
      Height          =   480
      Left            =   5850
      TabIndex        =   1
      Tag             =   "&Cancel"
      Top             =   4365
      Width           =   1215
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   4605
      TabIndex        =   0
      Tag             =   "&OK"
      Top             =   4365
      Width           =   1215
   End
End
Attribute VB_Name = "frmBusquedaGeneral4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public oParent As Object
Public sQuery As String, Campo As Integer, lvSW As Boolean
Dim Rs_Carga As New ADODB.Recordset

Sub Cargar_Datos()
On Error GoTo Cargar_DatosErr

Set DGridLista.ADORecordset = CargarRecordSetDesconectado(sQuery, cCONNECT)

'If DGridLista.Columns.Count = 2 Then
'    DGridLista.Columns(2).Width = 4000
'End If

With oParent
    .codigo = ""
    .Descripcion = ""
    
End With
Exit Sub
Resume
Cargar_DatosErr:
    Set Rs_Carga = Nothing
    ErrorHandler Err, "Cargar_Datos"
End Sub

Private Sub DGridlista_DblClick()
    With oParent
        If DGridLista.RowCount > 0 Then DGridLista.ADORecordset.AbsolutePosition = DGridLista.RowIndex(DGridLista.Row)
        .codigo = DGridLista.Value(DGridLista.Columns(1).Index)
        
        If DGridLista.Columns.Count > 1 Then
            If IsNull(DGridLista.Value(DGridLista.Columns(2).Index)) Then
                .Descripcion = ""
            Else
                .Descripcion = DGridLista.Value(DGridLista.Columns(2).Index)
            End If
        End If
        
    End With

Unload Me
End Sub

Private Sub DGridLista_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        DGridlista_DblClick
    End If
End Sub

Private Sub DGridLista_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        DGridlista_DblClick
    Else
        If DGridLista.RowCount > 0 Then
            Dim Rs As New ADODB.Recordset
            Set Rs = DGridLista.ADORecordset
            Rs.MoveFirst
            Call BuscaCampo(Rs, Rs(Campo).Name, UCase(Chr(KeyAscii)))
            DGridLista.MoveToBookmark Rs.Bookmark
    '        Call DGridLista.Find(1, jgexContains, UCase(Chr(KeyAscii)))
            Set Rs = Nothing
        End If
    End If
End Sub

Private Sub Form_Activate()
    DGridLista.SetFocus
End Sub

Private Sub Form_Load()
Call FormSet(Me)
   SetGeneralGridEX DGridLista, 0, 1
   Campo = 0
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Set Rs_Carga = Nothing
End Sub
Private Sub CmdAceptar_Click()
    DGridlista_DblClick
End Sub
Private Sub CmdCancelar_Click()
oParent.codigo = ""
Unload Me
End Sub

