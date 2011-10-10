VERSION 5.00
Begin VB.Form frmAgregaCajaParaAuditoria 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Agregar Caja"
   ClientHeight    =   2460
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8340
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   8340
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2445
      Left            =   0
      TabIndex        =   7
      Top             =   -30
      Width           =   6345
      Begin VB.Frame fraTrabajador 
         Height          =   975
         Left            =   120
         TabIndex        =   13
         Top             =   960
         Visible         =   0   'False
         Width           =   5775
         Begin VB.TextBox TxtNom_Fabrica 
            Height          =   285
            Left            =   1920
            TabIndex        =   3
            Top             =   120
            Width           =   3585
         End
         Begin VB.TextBox Txtcod_Fabrica 
            Height          =   285
            Left            =   1200
            MaxLength       =   3
            TabIndex        =   2
            Top             =   120
            Width           =   705
         End
         Begin VB.TextBox TxtNom_Trabajador 
            Height          =   285
            Left            =   2520
            TabIndex        =   6
            Top             =   480
            Width           =   2985
         End
         Begin VB.TextBox TxtCod_Trabajador 
            Height          =   285
            Left            =   1680
            MaxLength       =   4
            TabIndex        =   5
            Top             =   480
            Width           =   780
         End
         Begin VB.TextBox TxtTip_Trabajador 
            Height          =   285
            Left            =   1200
            MaxLength       =   1
            TabIndex        =   4
            Top             =   480
            Width           =   420
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Fabrica:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   360
            TabIndex        =   15
            Top             =   240
            Width           =   705
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Trabajador:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   480
            Width           =   990
         End
      End
      Begin VB.CheckBox chkRechazado 
         Caption         =   "Rechazado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1920
         TabIndex        =   10
         Top             =   2040
         Width           =   1335
      End
      Begin VB.CheckBox chkauditado 
         Caption         =   "Auditado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   2040
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.TextBox txtCaja 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1140
         TabIndex        =   1
         Top             =   570
         Width           =   1725
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "01/01/2009"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   1140
         TabIndex        =   0
         Top             =   240
         Width           =   1725
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   180
         TabIndex        =   12
         Top             =   270
         Width           =   480
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Nª de Caja"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   180
         TabIndex        =   11
         Top             =   645
         Width           =   810
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   6480
      TabIndex        =   8
      Top             =   960
      Width           =   1400
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   6480
      TabIndex        =   16
      Top             =   240
      Width           =   1400
   End
End
Attribute VB_Name = "frmAgregaCajaParaAuditoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sopcion As String
Public PARENT As Object
Private strSQL  As String, sauditado As String
Public Codigo As String
Public Descripcion As String
Public TipoAdd  As String
Public srechazado As String


Private Sub Form_Load()
If sopcion = "2" Then
    chkauditado.Visible = True
    chkRechazado.Visible = True
    fraTrabajador.Visible = True
    
    
Else
    chkauditado.Visible = False
    chkRechazado.Visible = False
    fraTrabajador.Visible = False
        
End If

End Sub


Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral1
Dim Rs As New ADODB.Recordset

Set oTipo.oParent = Me

oTipo.sQuery = "CF_CONSULTA_TRABAJADORES_AUDITORES_ACABADOS    '$','$' ,'$','$','$'"
oTipo.sQuery = VBsprintf(oTipo.sQuery, Txtcod_Fabrica, TxtTip_Trabajador, TxtCod_Trabajador, TxtNom_Trabajador, Tipo)

oTipo.Caption = "Buscar Trabajador"
oTipo.Cargar_Datos

oTipo.DGridLista.Columns("Tipo").Width = 600
oTipo.DGridLista.Columns("Codigo").Width = 1000
oTipo.DGridLista.Columns("nombre").Width = 5000

If oTipo.DGridLista.RowCount > 1 Then
    oTipo.Show vbModal
Else
    Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("Tipo").Index)
    Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
    TipoAdd = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("nombre").Index)
End If

If Trim(Codigo) <> "" Then
    TxtTip_Trabajador.Text = Codigo
    TxtCod_Trabajador.Text = Descripcion
    TxtNom_Trabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    cmdAceptar.SetFocus
    
End If

Unload oTipo
Set oTipo = Nothing
Set Rs = Nothing
End Sub



Public Sub BUSCA_TIPTRABAJADOR(Tipo As Integer)
On Error GoTo hand
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Descripcion as 'Descripción' FROM  Rh_Tipo_Planilla WHERE Tip_Planilla = '" & Trim(Me.TxtTip_Trabajador.Text) & "' and cod_fabrica='" & Txtcod_Fabrica & "'"
                    Me.TxtTip_Trabajador.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
                    
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral1
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción as 'Descripción' FROM Rh_Tipo_Planilla WHERE Descripción LIKE '%" & Trim(Me.TxtTip_Trabajador.Text) & "%' and cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    Else
                        oTipo.sQuery = "SELECT Tip_Planilla as 'Código', Descripción AS 'Descripción' FROM Rh_Tipo_Planilla where cod_fabrica='" & Txtcod_Fabrica & "' ORDER BY Descripción"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.TxtTip_Trabajador = Trim(Codigo)
                        
                    End If
                    Set oTipo = Nothing
                    Set Rs = Nothing
    End Select
    Codigo = ""
    Descripcion = ""
    
Exit Sub
hand:
ErrorHandler Err, "BUSCA TIPO PLANILLA"
End Sub




Private Sub BuscaFabrica(Opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = "Select Cod_Fabrica, Nom_Fabrica From TG_EMPRESA WHERE "
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    TxtNom_Fabrica = Trim(TxtNom_Fabrica)
    sField = Txtcod_Fabrica
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Txtcod_Fabrica & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & TxtNom_Fabrica & "%'"
    End Select
    
    Txtcod_Fabrica = ""
    TxtNom_Fabrica = ""
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .Cargar_Datos
        
        Codigo = ""
        iRows = .DGridLista.RowCount
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("cod_fabrica").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Nom_fabrica").Index)
        End If
        
        
        If Codigo <> "" Then
            Txtcod_Fabrica = Codigo
            TxtNom_Fabrica = Descripcion
        End If
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing

    Set rstAux = Nothing
End Sub



Private Sub txtCaja_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then
  If sopcion = "1" Then
   cmdAceptar.SetFocus
  Else
  
    Txtcod_Fabrica.SetFocus
  End If
  End If
     Call SoloNumeros(txtCaja, KeyAscii)
End Sub

Private Sub cmdAceptar_Click()
    On Error GoTo SALTO_ERROR
    
    If sopcion = "1" Then
        strSQL = "EXEC AC_ACTUALIZA_CAJAS_PARA_AUDITAR_DIA 'I', '" & txtCaja & "','" & lblFecha.Caption & "'"
    Else
        If chkauditado.Value = Checked Then
            sauditado = "S"
           
        Else
            sauditado = "N"
        End If
        
        If chkRechazado.Value = Checked Then
            srechazado = "S"
           
        Else
            srechazado = "N"
        End If
        
        
        
        strSQL = "EXEC Ac_Actualiza_Cajas_Auditadas_Dia 'I', '" & txtCaja & "','" & lblFecha.Caption & "','" & sauditado & "','" & srechazado & "','" & TxtTip_Trabajador.Text & "','" & TxtCod_Trabajador.Text & "'"
        
    End If
   Call ExecuteSQL(cCONNECT, strSQL)
    'txtCaja = Empty: txtCaja.SetFocus
    MsgBox (" SE REGISTRO SATISFACTORIAMENTE ")
    Unload Me
    With PARENT
        .cmdBuscar_Click
        If .GridEX1.RowCount > 0 Then
            .GridEX1.Row = .GridEX1.RowCount
            
        End If
    End With
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical
    txtCaja = Empty: txtCaja.SetFocus
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 1
    If Txtcod_Fabrica <> "" Then
         TxtTip_Trabajador.SetFocus
    End If
End If
End Sub




Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
    Call BUSCATRABAJADOR(1)
     End If
  
   

End Sub


Private Sub TxtNom_Fabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    BuscaFabrica 2
    If TxtNom_Fabrica.Text <> "" Then
         TxtTip_Trabajador.SetFocus
    End If
End If
End Sub

Private Sub TxtNom_Trabajador_KeyPress(KeyAscii As Integer)
      If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(2)
     End If
End Sub


Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(Me.TxtTip_Trabajador.Text) = "" Then
            Call Me.BUSCA_TIPTRABAJADOR(3)
            
        Else
            Call Me.BUSCA_TIPTRABAJADOR(1)
        End If
        TxtCod_Trabajador.SetFocus
        
    End If
End Sub
