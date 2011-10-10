VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmVerSegundas 
   ClientHeight    =   5055
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9615
   LinkTopic       =   "Form1"
   ScaleHeight     =   5055
   ScaleWidth      =   9615
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4320
      TabIndex        =   1
      Top             =   4440
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   900
      Custom          =   "0~0~SALIR~True~True~&Salir~0~0~1~~0~False~False~&Salir~"
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3495
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6165
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ScrollToolTipColumn=   ""
      AllowEdit       =   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmVerSegundas.frx":0000
      Column(2)       =   "FrmVerSegundas.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmVerSegundas.frx":016C
      FormatStyle(2)  =   "FrmVerSegundas.frx":02A4
      FormatStyle(3)  =   "FrmVerSegundas.frx":0354
      FormatStyle(4)  =   "FrmVerSegundas.frx":0408
      FormatStyle(5)  =   "FrmVerSegundas.frx":04E0
      FormatStyle(6)  =   "FrmVerSegundas.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmVerSegundas.frx":0678
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "DETALLE DE CLASIFICACIÓN SEGUNDAS POR OP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2400
      TabIndex        =   2
      Top             =   120
      Width           =   4935
   End
End
Attribute VB_Name = "FrmVerSegundas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sop As String
Public Sfabrica As String

Public Sub CARGAR()
Dim strSQL As String
Dim RS As New ADODB.Recordset

strSQL = "cc_muestra_detalle_Clasificacion_por_op_nuevo '" & Sfabrica & "','" & Sop & "'"
Set RS = CargarRecordSetDesconectado(strSQL, cCONNECT)

Set GridEX1.ADORecordset = RS

GridEX1.Columns("Fecha_Clasificacion").Caption = "Fecha"
GridEX1.Columns("op").Caption = "OP"
GridEX1.Columns("des_present").Caption = "Present"
GridEX1.Columns("cod_talla").Caption = "Talla"
GridEX1.Columns("num_prendas").Caption = "Prendas"

End Sub

Private Sub Form_Load()
Label1.Caption = "DETALLE DE CLASIFICACIÓN SEGUNDAS POR OP :" & Sop
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
        Case "SALIR"
            Unload Me
    End Select
End Sub
