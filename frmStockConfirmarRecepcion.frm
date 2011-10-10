VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmStockConfirmarRecepcion 
   Caption         =   "Stock por Confirmar Recepcion"
   ClientHeight    =   2145
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3990
   LinkTopic       =   "Form1"
   ScaleHeight     =   2145
   ScaleWidth      =   3990
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame Frame2 
      Height          =   1260
      Left            =   510
      TabIndex        =   1
      Top             =   90
      Width           =   2970
      Begin VB.OptionButton opt1 
         Caption         =   "En Acabados- Inspeccion Final"
         Height          =   375
         Left            =   105
         TabIndex        =   4
         Top             =   120
         Value           =   -1  'True
         Width           =   2505
      End
      Begin VB.OptionButton opt2 
         Caption         =   "En Transito"
         Height          =   255
         Left            =   105
         TabIndex        =   3
         Top             =   495
         Width           =   1695
      End
      Begin VB.OptionButton opt3 
         Caption         =   "Segunda Fase"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   510
      Left            =   765
      TabIndex        =   0
      Top             =   1485
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmStockConfirmarRecepcion.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   1230
      Top             =   3030
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmStockConfirmarRecepcion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim strSQL As String
Dim opcion As String
Dim codigoFa As String
Dim Proceso As String
Dim stCod_Cliente As String
Dim sCod_Fabrica As String
Dim nivelAgrupamiento As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "IMPRIMIR"
    If opt1.Value = True Then
        Reporte
    End If
    Case "SALIR"
        Unload Me
End Select
End Sub


Sub Reporte()

Dim Rs As New ADODB.Recordset
Dim oo As Object
Dim strSQL As String
Dim sRuta_Logo As String

On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo=ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)

    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptPrendasporConf.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", cCONNECT, sRuta_Logo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set Rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub
