VERSION 5.00
Begin VB.Form frmImprime 
   Caption         =   "Imprime"
   ClientHeight    =   1464
   ClientLeft      =   60
   ClientTop       =   348
   ClientWidth     =   4596
   LinkTopic       =   "Form1"
   ScaleHeight     =   1464
   ScaleWidth      =   4596
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   495
      Left            =   960
      TabIndex        =   0
      Top             =   360
      Width           =   2295
   End
End
Attribute VB_Name = "frmImprime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    Reporte
End Sub
Sub Reporte()

Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion



    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\Rptddd.XLT"
    
    'Set rs = GetDataSet(cCONNECT, "PLANEAMIENTO_ANALISIS_DESPACHO_A_CORTE_SEGUN_FECHAS '','S'")
    'If rs.RecordCount Then
        oo.Visible = True
        oo.Run "REPORTE", "", cCONNECT
        oo.Visible = True
        Set oo = Nothing
    'End If
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub
