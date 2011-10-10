VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmVerDetalleMov 
   Caption         =   "Detalle movimientos"
   ClientHeight    =   5850
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9255
   LinkTopic       =   "Form1"
   ScaleHeight     =   5850
   ScaleWidth      =   9255
   StartUpPosition =   1  'CenterOwner
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   4320
      TabIndex        =   1
      Top             =   5280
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
      Height          =   5175
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   9128
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmVerDetalleMov.frx":0000
      Column(2)       =   "frmVerDetalleMov.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmVerDetalleMov.frx":016C
      FormatStyle(2)  =   "frmVerDetalleMov.frx":02A4
      FormatStyle(3)  =   "frmVerDetalleMov.frx":0354
      FormatStyle(4)  =   "frmVerDetalleMov.frx":0408
      FormatStyle(5)  =   "frmVerDetalleMov.frx":04E0
      FormatStyle(6)  =   "frmVerDetalleMov.frx":0598
      ImageCount      =   0
      PrinterProperties=   "frmVerDetalleMov.frx":0678
   End
End
Attribute VB_Name = "frmVerDetalleMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cod_almacen As String
Public cod_fabrica As String
Public cod_ordpro As String
Public cod_present As Integer
Public cod_talla As String
Public nummovstk As String

Sub MOSTRAR()
    Dim strSql As String
    On Error GoTo Fin
        strSql = "cf_muestra_detalle_movs_stocks_prendas '" & cod_almacen & "','" & cod_fabrica & "','" & cod_ordpro & "','" & cod_present & "','" & cod_talla & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "SALIR"
        Unload Me
    End Select
End Sub
Sub MostrarDetalleProtos()
    Dim strSql As String
    On Error GoTo Fin
    strSql = "exec cf_muestra_detalle_movs_stocks_protos '" & cod_almacen & "'," & nummovstk & ""
    '" & cod_almacen & "','" & cod_fabrica & "','" & cod_ordpro & "','" & cod_present & "','" & cod_talla & "'"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSql, cCONNECT)
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub
