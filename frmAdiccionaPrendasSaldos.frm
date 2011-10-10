VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmAdiccionaPrendasSaldos 
   Caption         =   "Adicciona Caja"
   ClientHeight    =   2055
   ClientLeft      =   5025
   ClientTop       =   945
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   ScaleHeight     =   2055
   ScaleWidth      =   5655
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   2
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdiccionaPrendasSaldos.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5415
      Begin VB.TextBox txtprendas 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   720
         Width           =   2295
      End
      Begin VB.TextBox txtCodBarra 
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   315
         Width           =   2295
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Nro de Prendas"
         Height          =   195
         Left            =   360
         TabIndex        =   5
         Top             =   720
         Width           =   1110
      End
      Begin VB.Label Label1 
         Caption         =   "Código Barra"
         Height          =   255
         Left            =   360
         TabIndex        =   4
         Top             =   360
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmAdiccionaPrendasSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Nosalir As Boolean

Public codBarra As String
Public Codigo As String
Public Descripcion As String
Public strSQL As String
Public fecRealizacion As String

Public scorrecliente As String
Public scorprendas As String
Public snumprendas As String



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        If txtCodBarra.Text = "" Or txtprendas.Text = "" Then
            MsgBox "Debe ingresar el Código de Barra o el número de prendas"
            txtCodBarra.SetFocus
            Exit Sub
         End If
        Salvar_Datos
    Case "CANCELAR"
        Me.codBarra = ""
        Unload Me
End Select
End Sub


Public Sub MOSTRAR()
'txtCodBarra.Text = scorprendas
'txtprendas.Text = snumprendas
End Sub

Sub Salvar_Datos()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    Dim x As Integer
    x = Len(txtCodBarra.Text)

    Dim valor As String
    valor = Mid(txtCodBarra.Text, 1, x - 1)
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans
''''''''''''''''''''

        strSQL = "EXEC UP_AGREGA_tg_embarque_saldos_detalle '" & _
        scorrecliente & "','" & _
        valor & "','" & _
        txtprendas.Text & _
        "'"

        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"

        Frm_Detalle_Saldos_Prendas.MOSTRAR
        txtCodBarra.Text = ""
        txtprendas.Text = ""
        txtCodBarra.SetFocus
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    Nosalir = True
    Me.txtCodBarra.SetFocus
    
    SelectionText Me.txtCodBarra
    ErrorHandler Err, "Salvar_Datos"
End Sub


Private Sub txtCodBarra_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtprendas.SetFocus
End If
End Sub

Private Sub txtprendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FunctButt1.SetFocus
End If
End Sub
