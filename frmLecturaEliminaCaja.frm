VERSION 5.00
Begin VB.Form frmLecturaEliminaCaja 
   Caption         =   "Revertir Caja"
   ClientHeight    =   2745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5145
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   5145
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtNombre_Modulo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2520
      TabIndex        =   12
      Top             =   1215
      Width           =   2490
   End
   Begin VB.TextBox txtCod_Modulo 
      Enabled         =   0   'False
      Height          =   285
      Left            =   1560
      TabIndex        =   11
      Top             =   1200
      Width           =   840
   End
   Begin VB.TextBox TxtTalla 
      BackColor       =   &H80000013&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   1560
      TabIndex        =   6
      Top             =   2280
      Width           =   975
   End
   Begin VB.TextBox TxtdesPresent 
      BackColor       =   &H80000013&
      Enabled         =   0   'False
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   1560
      TabIndex        =   5
      Top             =   1920
      Width           =   3435
   End
   Begin VB.TextBox txtDes_estpro 
      BackColor       =   &H80000013&
      Enabled         =   0   'False
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2355
      TabIndex        =   4
      Top             =   1560
      Width           =   2625
   End
   Begin VB.TextBox txtCod_Ordpro 
      BackColor       =   &H80000013&
      Enabled         =   0   'False
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Top             =   1560
      Width           =   795
   End
   Begin VB.OptionButton OptCliente 
      Caption         =   "Banner"
      Height          =   375
      Index           =   1
      Left            =   3000
      TabIndex        =   2
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.OptionButton OptCliente 
      Caption         =   "Otros Clientes"
      Height          =   375
      Index           =   0
      Left            =   960
      TabIndex        =   1
      Top             =   120
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtCodBarra2 
      Height          =   375
      Left            =   1560
      TabIndex        =   0
      Top             =   720
      Width           =   3495
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Módulo"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   1305
      Width           =   525
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Talla"
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   2385
      Width           =   345
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Presentacion"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   2025
      Width           =   930
   End
   Begin VB.Label lblOrdPro 
      AutoSize        =   -1  'True
      Caption         =   "NP :"
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   1590
      Width           =   315
   End
   Begin VB.Label Label1 
      Caption         =   "Nro de Caja"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   840
      Width           =   1455
   End
End
Attribute VB_Name = "frmLecturaEliminaCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public codBarra As String
Dim Nosalir As Boolean


Sub Eliminar_Caja(SNumCaja As Long)
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
    
    
If SNumCaja <> 0 Then
        Set rs = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & SNumCaja & "'")
        If Not rs Is Nothing Then
            If rs.RecordCount = 1 Then
                rs.MoveFirst
                Me.txtCod_Ordpro = rs!cod_ordpro
                Me.txtDes_estpro = rs!DES_ESTPRO
                Me.TxtdesPresent = rs!Present
                Me.TxtTalla = rs!Talla
            End If
        End If
        'Me.cmdAceptar.SetFocus
        Set rs = Nothing
End If
    
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans


        strSQL = "EXEC AC_REVIERTE_LECTURA_PRODUCCION_ENCAJADO'" & _
        SNumCaja & "','" & _
        "S" & "','" & _
        vusu & "','" & _
        ComputerName() & "'"



        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        'MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
        Set rs = Nothing
        codBarra = SNumCaja
        'Unload Me
        'LimpiaDatos
        Nosalir = False
    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    Nosalir = True
    SelectionText Me.txtCodBarra2
    ErrorHandler Err, "Eliminar_Caja"
End Sub


Private Sub Form_Load()
Nosalir = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
        codBarra = ""
    End If
End Sub

Private Sub OptCliente_Click(Index As Integer)
txtCodBarra2.SetFocus
End Sub

Private Sub txtCodBarra2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Dim lCod_BarraBanner As Long, lCod_CajaPropio As Long
      Dim rs As New ADODB.Recordset
    

'        If OptCliente(1).Value = True Then
''            lCod_BarraBanner = Mid(txtCodBarra2.Text, 10, 10)
'            lCod_BarraBanner = txtCodBarra2.Text
'
''            If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja_Cliente=" & lCod_BarraBanner & "", cCONNECT) = "00005" Then
'            If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & lCod_BarraBanner & "", cCONNECT) = "00005" Then
''                lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja_Cliente=" & lCod_BarraBanner & "", cCONNECT)
'                lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja=" & lCod_BarraBanner & "", cCONNECT)
'
'            Else
'                MsgBox "La caja no pertenece al cliente banner", vbCritical, "Error de Usuario"
'                Exit Sub
'            End If
'        Else
                    Dim sCod_Barras_Cadena As Long
                    
                    If Len(Trim(txtCodBarra2.Text)) >= 10 Then
                    
                        sCod_Barras_Cadena = Mid(txtCodBarra2.Text, 13, 7)
                        
                        lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja_Cliente=" & sCod_Barras_Cadena & "", cCONNECT)
                            
                          If lCod_CajaPropio = 0 Then
                                 MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                                 Exit Sub
                          ElseIf IsNull(lCod_CajaPropio) Then
                                 MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                                 Exit Sub
                          End If
                        
                    Else
                        lCod_CajaPropio = txtCodBarra2.Text
                    End If
                    
            
                        

                    
                    
                    
'        End If
        
        Set rs = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & lCod_CajaPropio & "'")
        If Not rs Is Nothing Then
            If rs.RecordCount = 1 Then
                rs.MoveFirst
                Me.txtCod_Ordpro = rs!cod_ordpro
                Me.txtDes_estpro = rs!DES_ESTPRO
                Me.TxtdesPresent = rs!Present
                Me.TxtTalla = rs!Talla
                                
                Eliminar_Caja (lCod_CajaPropio)
                txtCodBarra2.Text = ""
                txtCod_Ordpro.Text = ""
                txtDes_estpro.Text = ""
                TxtdesPresent.Text = ""
                TxtTalla.Text = ""
                'Unload Me
            End If
        End If


'MsgBox lCod_CajaPropio
End If
End Sub

