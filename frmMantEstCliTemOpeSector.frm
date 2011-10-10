VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmMantEstCliTemOpeSector 
   Caption         =   "Form1"
   ClientHeight    =   2535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7215
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   7215
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   6975
      Begin VB.TextBox TxtTiempoEstandar 
         Height          =   285
         Left            =   1920
         TabIndex        =   2
         Top             =   1080
         Width           =   1305
      End
      Begin VB.TextBox TxtCodOperacion 
         Height          =   285
         Left            =   1920
         TabIndex        =   0
         Top             =   600
         Width           =   825
      End
      Begin VB.TextBox TxtDesOperacion 
         Height          =   285
         Left            =   2760
         TabIndex        =   1
         Top             =   600
         Width           =   3360
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Tiempo Estandar (min.)"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   1620
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Operacion:"
         Height          =   195
         Left            =   960
         TabIndex        =   5
         Top             =   600
         Width           =   780
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2400
      TabIndex        =   3
      Top             =   1920
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmMantEstCliTemOpeSector.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmMantEstCliTemOpeSector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public sAccion As String
Public sCodCliente As String
Public sCodTemCli As String
Public sCodEstCli As String
Public sCodSector As String

Public Codigo As String
Public Descripcion As String

Private Sub BUSCA_OPERACION()

Dim rstAux As ADODB.Recordset
    
    strSQL = "cf_muestra_Operaciones_Generales_por_Sector '" & sCodSector & "'"
    TxtCodOperacion = Trim(TxtCodOperacion)
    TxtDesOperacion = Trim(TxtDesOperacion)
    TxtCodOperacion = ""
    TxtDesOperacion = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSQL
        .Cargar_Datos
        
        .DGridLista.Columns("Operacion").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 2500
        
         Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodOperacion = Trim(rstAux!Operacion)
            TxtDesOperacion = Trim(rstAux!Descripcion)
             TxtTiempoEstandar.SetFocus
            Codigo = ""
        End If
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
End Sub


Sub Salvar_Datos()
On Error GoTo errGrabar

strSQL = "Tg_Up_MAn_EstcliTem_Operaciones_Sectores  '" & sAccion & "','" & sCodCliente & "','" & sCodTemCli & "','" & sCodEstCli & "','" & TxtCodOperacion.Text & "','" & sCodSector & "','" & TxtTiempoEstandar.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL
MsgBox ("se registro correctamente")
Unload Me
Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
 
  Case "ACEPTAR"
  
 Call Salvar_Datos
    
  Case "CANCELAR"
     Unload Me
End Select
End Sub

Private Sub TxtCodOperacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      BUSCA_OPERACION
    End If
End Sub


Private Sub TxtDesOperacion_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
      BUSCA_OPERACION
    End If
End Sub

Private Sub TxtTiempoEstandar_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
      FunctButt1.SetFocus
    Else
        SoloNumeros TxtTiempoEstandar, KeyAscii, True, 3
    End If
End Sub
