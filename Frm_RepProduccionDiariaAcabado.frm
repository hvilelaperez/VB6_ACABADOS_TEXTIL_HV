VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form Frm_RepProduccionDiariaAcabado 
   Caption         =   "Reporte Gerencial de Acabados"
   ClientHeight    =   1245
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5130
   LinkTopic       =   "Form1"
   ScaleHeight     =   1245
   ScaleWidth      =   5130
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir II"
      Height          =   495
      Left            =   960
      TabIndex        =   5
      Top             =   600
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DtpDesde 
      Height          =   255
      Left            =   960
      TabIndex        =   0
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   112263169
      CurrentDate     =   43710
   End
   Begin MSComCtl2.DTPicker DtpHasta 
      Height          =   255
      Left            =   3360
      TabIndex        =   1
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      Format          =   112263169
      CurrentDate     =   43710
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   525
      Left            =   2085
      TabIndex        =   4
      Top             =   555
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   926
      Custom          =   $"Frm_RepProduccionDiariaAcabado.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin VB.Label Label1 
      Caption         =   "Desde"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Hasta"
      Height          =   255
      Left            =   2520
      TabIndex        =   2
      Top             =   120
      Width           =   855
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   960
      Top             =   2280
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "Frm_RepProduccionDiariaAcabado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim STRsql As String

Private Sub Command1_Click()

On Error GoTo ErrorImpresion
Dim oo As Object
Dim rsResult As ADODB.Recordset
Dim rsResulx As ADODB.Recordset

    STRsql = "EXEC Sp_ProduccionDiariaAcabadoPrendas '" & DtpDesde.Value & "','" & DtpHasta.Value & "'"
    Set rsResult = GetDataSet(cCONNECT, STRsql)
        
    STRsql = "EXEC Sp_ProduccionDiariaAcabadoPrendasResumen '" & DtpDesde.Value & "','" & DtpHasta.Value & "'"
    Set rsResulx = GetDataSet(cCONNECT, STRsql)
        
    If rsResult.RecordCount > 0 Then
        Set oo = CreateObject("excel.application")
        oo.Workbooks.Open vRuta & "\Rpt_ProduccionDiariaAcabadoPrendas.xltm"
        oo.Visible = True
        oo.DisplayAlerts = False
        oo.Run "reporte", DtpDesde.Value, DtpHasta.Value, rsResult, rsResulx, cCONNECT
        Set oo = Nothing
    Else
        MsgBox "No existen datos para imprimir", vbInformation, "Información"
    End If
    
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"
    
End Sub

Private Sub Form_Load()
DtpDesde.Value = Date - 7
DtpHasta.Value = Date
End Sub
Private Sub Imprimir_Status()
On Error GoTo ErrorImpresion
Dim oo As Object
Dim rsResult As ADODB.Recordset
    
    STRsql = "EXEC Sp_ProduccionDiariaAcabado '" & DtpDesde.Value & "','" & DtpHasta.Value & "'"
    
    Set rsResult = GetDataSet(cCONNECT, STRsql)
        
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rpt_ProduccionDiariaAcabado.xltm"
    oo.Visible = True
    oo.DisplayAlerts = False
    oo.Run "reporte", DtpDesde.Value, DtpHasta.Value, rsResult, cCONNECT

    Set oo = Nothing
    Exit Sub
    
ErrorImpresion:
    Set oo = Nothing
    MsgBox "Hubo error en la impresion del Reporte" & Err.Description, vbCritical, "Impresion"

End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
On Error GoTo ErrorBotones

Select Case ActionName

       Case "IMPRIMIR"

            If DtpDesde.Value <= DtpHasta.Value Then
                Call Imprimir_Status
            Else
                MsgBox "La fecha desde no puede ser mayor a la fecha hasta", vbInformation, "Información"
                Exit Sub
            End If

       Case "SALIR"
           Unload Me
End Select

    Exit Sub
ErrorBotones:

    MsgBox "Hubo error en grabar" & Err.Description, vbCritical, "Grabar"
End Sub
