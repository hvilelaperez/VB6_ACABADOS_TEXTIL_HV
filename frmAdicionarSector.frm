VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmAdicionarSector 
   Caption         =   "Adicionar Sector"
   ClientHeight    =   1725
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5685
   LinkTopic       =   "Form1"
   ScaleHeight     =   1725
   ScaleWidth      =   5685
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   0
      TabIndex        =   2
      Top             =   120
      Width           =   5655
      Begin VB.TextBox TxtDescripcion 
         Height          =   285
         Left            =   1320
         TabIndex        =   0
         Top             =   240
         Width           =   3360
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Descripcion:"
         Height          =   195
         Left            =   360
         TabIndex        =   3
         Top             =   240
         Width           =   885
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   1
      Top             =   1080
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdicionarSector.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAdicionarSector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCodSector As String
Public strSQL  As String
Public sOperacion As String
Public sAccion As String


Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
        
    Case "CANCELAR"
        Unload Me
End Select
End Sub


Sub Salvar_Datos()
On Error GoTo errGrabar
'strSQL = "Cf_Up_MAn_Sectores_Operaciones_Generales '" & sCodSector & "','I','','" & TxtDescripcion.Text & "'"
strSQL = "Cf_Up_MAn_Sectores_Operaciones_Generales '" & sCodSector & "','" & sAccion & "','" & sOperacion & "','" & TxtDescripcion.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL
MsgBox ("se registro correctamente")
Unload Me


Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub

Private Sub TxtDescripcion_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
FunctButt1.SetFocus
End If


End Sub
