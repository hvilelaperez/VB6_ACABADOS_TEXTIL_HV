VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmModificaFecProgEmbarque 
   Caption         =   "Modfica Fecha Programada de Embarque"
   ClientHeight    =   2505
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   2505
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   1
      Top             =   1680
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModificaFecProgEmbarque.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   4215
      Begin VB.TextBox txtCod_TipOrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2115
         TabIndex        =   5
         Top             =   360
         Width           =   405
      End
      Begin VB.TextBox txtCod_OrdPro 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2565
         TabIndex        =   4
         Top             =   360
         Width           =   885
      End
      Begin MSComCtl2.DTPicker dtpFecProEmbarque 
         Height          =   300
         Left            =   2175
         TabIndex        =   2
         Top             =   780
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   529
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   62062593
         CurrentDate     =   39182
      End
      Begin VB.Label Label1 
         Caption         =   "Orden"
         Height          =   225
         Left            =   480
         TabIndex        =   6
         Top             =   390
         Width           =   1620
      End
      Begin VB.Label Label19 
         Caption         =   "Fecha de Embarque Programada"
         Height          =   375
         Left            =   480
         TabIndex        =   3
         Top             =   720
         Width           =   1620
      End
   End
End
Attribute VB_Name = "frmModificaFecProgEmbarque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit




Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Sub Salvar_Datos()
    Dim Con As New ADODB.Connection
    Dim Rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    
    
    Screen.MousePointer = vbHourglass
    
    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open
            
        Con.BeginTrans

        
        strSQL = "EXEC PL_UP_MAN_ORDENES_A_PROGRAMAR_FECHA_PROGRAMADA  '" & _
        txtCod_TipOrdPro & "','" & _
        txtCod_OrdPro & "','" & _
        dtpFecProEmbarque & "'"
        
        
        
        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans
        
        
        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
        Set Rs = Nothing
        Unload Me
        
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

