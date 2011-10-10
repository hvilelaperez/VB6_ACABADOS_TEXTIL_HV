VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmModificaCaja 
   Caption         =   "Modifica Caja"
   ClientHeight    =   3495
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   ScaleHeight     =   3495
   ScaleWidth      =   5655
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   5415
      Begin VB.CheckBox chkRetenidoAcabado 
         Caption         =   "Retenido por acabado"
         Height          =   285
         Left            =   360
         TabIndex        =   12
         Top             =   2250
         Width           =   2055
      End
      Begin VB.TextBox txtCodBarra 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   555
         Width           =   2295
      End
      Begin VB.CommandButton cmdBuscaOperario 
         Caption         =   "Peso Bruto"
         Height          =   330
         Left            =   2760
         TabIndex        =   4
         Top             =   1440
         Width           =   1410
      End
      Begin VB.TextBox txtPesoBruto 
         Height          =   285
         Left            =   1800
         TabIndex        =   3
         Text            =   "0"
         Top             =   1485
         Width           =   840
      End
      Begin VB.TextBox txtPesoNeto 
         Height          =   285
         Left            =   1800
         TabIndex        =   5
         Text            =   "0"
         Top             =   1890
         Width           =   840
      End
      Begin VB.TextBox TxtDes_Dimension 
         Height          =   300
         Left            =   2520
         TabIndex        =   2
         Top             =   960
         Width           =   2685
      End
      Begin VB.TextBox TxtCod_Dimension 
         Height          =   285
         Left            =   1800
         TabIndex        =   1
         Top             =   960
         Width           =   675
      End
      Begin VB.Label Label1 
         Caption         =   "Nro de Caja"
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Peso Bruto"
         Height          =   195
         Left            =   360
         TabIndex        =   10
         Top             =   1560
         Width           =   780
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Peso Neto"
         Height          =   195
         Left            =   360
         TabIndex        =   9
         Top             =   1965
         Width           =   750
      End
      Begin VB.Label Label7 
         Caption         =   "Dimension Caja"
         Height          =   225
         Left            =   360
         TabIndex        =   8
         Top             =   1005
         Width           =   1275
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1440
      TabIndex        =   6
      Top             =   2880
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmModificaCaja.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmModificaCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String

Private Sub Form_Load()
''''
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
        'If Not Nosalir Then Unload Me
        Unload Me
    Case "CANCELAR"
        Unload Me
End Select
End Sub

Private Sub TxtCod_Dimension_GotFocus()
    SelectionText txtPesoBruto
End Sub

Private Sub TxtCod_Dimension_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Dimension.Text) = "" Then
            BUSCA_DIMENSION (3)
        Else
            BUSCA_DIMENSION (1)
        End If
    End If
End Sub

Private Sub TxtDes_Dimension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtDes_Dimension.Text) = "" Then
            BUSCA_DIMENSION (3)
        Else
            BUSCA_DIMENSION (2)
        End If
    End If
End Sub

Public Sub BUSCA_DIMENSION(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Des_dimensionCaja as Descripcion FROM CF_DimensionCaja WHERE Cod_DimensionCaja = '" & Trim(Me.TxtCod_Dimension.Text) & "'"
                    Me.TxtDes_Dimension.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    txtPesoBruto.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_dimensionCaja as Codigo, Des_dimensionCaja as Descripcion FROM CF_DimensionCaja WHERE Des_DimensionCaja like '%" & Trim(TxtDes_Dimension.Text) & "%' order by 2"
                    Else
                        oTipo.sQuery = "SELECT Cod_dimensionCaja as Codigo, Des_dimensionCaja as Descripcion FROM CF_DimensionCaja order by 2"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Me.TxtCod_Dimension.Text = Trim(Codigo)
                         Me.TxtDes_Dimension.Text = Trim(Descripcion)
                         txtPesoBruto.SetFocus
                         Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
End Sub
Private Sub txtPesoBruto_GotFocus()
    SelectionText txtPesoNeto
End Sub
Private Sub txtPesoBruto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtPesoNeto.SetFocus
    Else
        SoloNumeros txtPesoBruto, KeyAscii, True, 3, 6
    End If
End Sub

Private Sub txtPesoNeto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'if Me.txtPesoNeto
        'If Me.txtPesoNeto > Me.txtPesoBruto Then
        '     MsgBox "Peso Neto debe Ser Menos a Peso Bruto.", vbInformation, "Mensaje"
        'Else
            FunctButt1.SetFocus
        'End If
    Else
        SoloNumeros txtPesoNeto, KeyAscii, True, 3, 6
    End If
End Sub

Sub Salvar_Datos()
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    Dim sCod_FabricaA As String
        
    Screen.MousePointer = vbHourglass

    Dim flgRetenido As String
    flgRetenido = IIf(chkRetenidoAcabado.Value = 1, "S", "N")
        strSQL = "EXEC UP_CF_CAJADESPACHO '" & _
        txtCodBarra & "','" & _
        TxtCod_Dimension & "','" & _
        txtPesoBruto & "','" & _
        txtPesoNeto & "','" & flgRetenido & "'"


        ExecuteCommandSQL cCONNECT, strSQL

        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

