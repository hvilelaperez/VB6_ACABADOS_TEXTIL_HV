VERSION 5.00
Begin VB.Form frmEliminaCaja 
   Caption         =   "Elimina Caja"
   ClientHeight    =   2610
   ClientLeft      =   5025
   ClientTop       =   3345
   ClientWidth     =   5910
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2610
   ScaleWidth      =   5910
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   495
      Left            =   2880
      TabIndex        =   6
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "&Aceptar"
      Default         =   -1  'True
      Height          =   495
      Left            =   1560
      TabIndex        =   5
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1815
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   5655
      Begin VB.TextBox txtCodBarra 
         Height          =   285
         Left            =   1680
         TabIndex        =   0
         Top             =   240
         Width           =   2295
      End
      Begin VB.TextBox txtCod_Ordpro 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   645
         Width           =   795
      End
      Begin VB.TextBox txtDes_estpro 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         Height          =   285
         Left            =   2475
         TabIndex        =   2
         Top             =   645
         Width           =   2625
      End
      Begin VB.TextBox TxtdesPresent 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         Height          =   300
         Left            =   1680
         TabIndex        =   3
         Top             =   1005
         Width           =   3435
      End
      Begin VB.TextBox TxtTalla 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         Height          =   300
         Left            =   1680
         TabIndex        =   4
         Top             =   1365
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Nro de Caja"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   285
         Width           =   1455
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "NP :"
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   675
         Width           =   315
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Presentacion"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1110
         Width           =   930
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Talla"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   1470
         Width           =   345
      End
   End
End
Attribute VB_Name = "frmEliminaCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim Nosalir As Boolean
Public codBarra As String
Public strSQL As String

Private Sub cmdAceptar_Click()
            Eliminar_Caja
            If Not Nosalir Then Unload Me
End Sub

Private Sub cmdCancelar_Click()
        codBarra = ""
        Unload Me
End Sub

Private Sub Form_Load()
    Nosalir = False
    'txtNombre_Modulo = txtNombre_Modulo
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
        codBarra = ""
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
            Eliminar_Caja
            Unload Me
    Case "CANCELAR"
        codBarra = ""
        Unload Me
End Select
End Sub


Sub Eliminar_Caja()
    Dim Con As New ADODB.Connection
    Dim RS As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    
    
If txtCodBarra <> "" Then
        Set RS = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & Me.txtCodBarra & "'")
        If Not RS Is Nothing Then
            If RS.RecordCount = 1 Then
                RS.MoveFirst
                Me.txtCod_Ordpro = RS!cod_ordpro
                Me.txtDes_estpro = RS!DES_ESTPRO
                Me.TxtdesPresent = RS!Present
                Me.TxtTalla = RS!Talla
            End If
        End If
        'Me.cmdAceptar.SetFocus
        Set RS = Nothing
End If
    
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans


        strSQL = "EXEC AC_REVIERTE_LECTURA_PRODUCCION_ENCAJADO'" & _
        txtCodBarra & "','" & _
        "S" & "','" & _
        vusu & "','" & _
        ComputerName() & "'"



        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
        Set RS = Nothing
        codBarra = Me.txtCodBarra
        'Unload Me
        'LimpiaDatos
        Nosalir = False
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    Nosalir = True
    SelectionText Me.txtCodBarra
    ErrorHandler Err, "Eliminar_Caja"
End Sub



Private Sub TxtCodBarra_KeyPress(KeyAscii As Integer)
  Dim RS As New ADODB.Recordset
    If KeyAscii = 13 Then
        Set RS = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & Me.txtCodBarra & "'")
        If Not RS Is Nothing Then
            If RS.RecordCount = 1 Then
                RS.MoveFirst
                Me.txtCod_Ordpro = RS!cod_ordpro
                Me.txtDes_estpro = RS!DES_ESTPRO
                Me.TxtdesPresent = RS!Present
                Me.TxtTalla = RS!Talla
            End If
        End If
        Me.cmdAceptar.SetFocus
    End If
End Sub

Private Sub txtCodBarra_LostFocus()
'Dim Rs As New ADODB.Recordset
'If txtCodBarra <> "" Then
'        Set Rs = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & Me.txtCodBarra & "'")
'        If Not Rs Is Nothing Then
'            If Rs.RecordCount = 1 Then
'                Rs.MoveFirst
'                Me.txtCod_Ordpro = Rs!COD_ORDPRO
'                Me.txtDes_estpro = Rs!DES_ESTPRO
'                Me.TxtdesPresent = Rs!Present
'                Me.TxtTalla = Rs!Talla
'            End If
'        End If
'        Me.cmdAceptar.SetFocus
'End If
End Sub
