VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmOpeDiarioSectores 
   Caption         =   "Form1"
   ClientHeight    =   3315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   ScaleHeight     =   3315
   ScaleWidth      =   8235
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   2415
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   8055
      Begin VB.TextBox TxtDesOperacion 
         Height          =   285
         Left            =   1920
         TabIndex        =   14
         Top             =   1440
         Width           =   5310
      End
      Begin VB.TextBox TxtPrendas 
         Height          =   285
         Left            =   960
         MaxLength       =   5
         TabIndex        =   6
         Top             =   1800
         Width           =   915
      End
      Begin VB.TextBox TxtDesModulo 
         Height          =   285
         Left            =   1920
         TabIndex        =   5
         Top             =   1080
         Width           =   5310
      End
      Begin VB.TextBox TxtCodModulo 
         Height          =   285
         Left            =   960
         MaxLength       =   5
         TabIndex        =   4
         Top             =   1080
         Width           =   915
      End
      Begin VB.TextBox txtEstilo 
         Height          =   285
         Left            =   1920
         TabIndex        =   3
         Top             =   690
         Width           =   5310
      End
      Begin VB.TextBox TxtOP 
         Height          =   285
         Left            =   960
         MaxLength       =   5
         TabIndex        =   2
         Top             =   690
         Width           =   915
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   960
         MaxLength       =   5
         TabIndex        =   0
         Top             =   360
         Width           =   585
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   1920
         TabIndex        =   1
         Top             =   360
         Width           =   5310
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   285
         Left            =   1560
         TabIndex        =   8
         Top             =   360
         Width           =   330
      End
      Begin VB.TextBox TxtOperacion 
         Height          =   285
         Left            =   960
         MaxLength       =   5
         TabIndex        =   15
         Top             =   1440
         Width           =   915
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Operacion"
         Height          =   195
         Left            =   100
         TabIndex        =   16
         Top             =   1485
         Width           =   735
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Prendas"
         Height          =   195
         Left            =   100
         TabIndex        =   13
         Top             =   1800
         Width           =   585
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Modulo"
         Height          =   195
         Left            =   100
         TabIndex        =   12
         Top             =   1125
         Width           =   525
      End
      Begin VB.Label lblNP 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   100
         TabIndex        =   11
         Top             =   735
         Width           =   225
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   100
         TabIndex        =   10
         Top             =   405
         Width           =   525
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   3120
      TabIndex        =   7
      Top             =   2640
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmOpeDiarioSectores.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmOpeDiarioSectores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public strSQL As String
Public Codigo As String
Public Descripcion As String
Public sCodSector As String
Public sAccion As String
Public sOperacion As String
Public sFecha As String

Public Sub BUSCA_FABRICA(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral1
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT Abr_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_FABRICA ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtAbr_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.TxtOP.SetFocus
End Sub


Private Sub cmdBuscaFabrica_Click()
Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Salvar_Datos
        
    Case "CANCELAR"
        Unload Me
End Select
End Sub


Private Sub txtAbr_Fabrica_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
        If Trim(txtAbr_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
End Sub




Private Sub TxtCodModulo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 BUSCA_MODULO
 End If
End Sub


Private Sub TxtDesModulo_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 BUSCA_MODULO
 End If
End Sub

Private Sub TxtDesOperacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Call BUSCA_OPERACION
End If
End Sub

Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    Dim scod_fabrica As String

        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        scod_fabrica = DevuelveCampo(strSQL, cCONNECT)

        TxtOP.Text = Format(Trim(TxtOP.Text), "00000")
        If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & scod_fabrica & "' AND cod_ordpro = '" & TxtOP.Text & "'", cCONNECT) > 0 Then
            strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
            Me.txtEstilo.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & DevuelveCampo(strSQL, cCONNECT) & "' AND a.Cod_OrdPro = '" & TxtOP.Text & "'", cCONNECT)
            Me.TxtCodModulo.SetFocus
        Else
            MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
        End If
    End If
End Sub



Private Sub BUSCA_MODULO()

Dim rstAux As ADODB.Recordset
    
    strSQL = "cf_muestra_modulos_produccion '" & sCodSector & "'"
    
    TxtCodModulo = Trim(TxtCodModulo)
    TxtDesModulo = Trim(TxtDesModulo)
    TxtCodModulo = ""
    TxtDesModulo = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Busqueda de Modulos"
        .DGridLista.Columns("Cod_Modulo").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 2500
        
         Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCodModulo = Trim(rstAux!Cod_Modulo)
            TxtDesModulo = Trim(rstAux!Descripcion)
            TxtOperacion.SetFocus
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
Dim scod_fabrica As String
scod_fabrica = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)

strSQL = "Cf_Up_Man_Avance_Diario_Operaciones_Sectores '" & sAccion & "','" & sCodSector & "','" & sFecha & "','" & scod_fabrica & "','" & TxtOP.Text & "','" & TxtCodModulo.Text & "','" & TxtOperacion.Text & "','" & TxtPrendas.Text & "'"
ExecuteCommandSQL cCONNECT, strSQL
MsgBox ("se registro correctamente")
Unload Me

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub


Private Sub BUSCA_OPERACION()

Dim rstAux As ADODB.Recordset
    
    strSQL = " select Operacion,Descripcion from Cf_Sectores_Operaciones_Generales WHERE cod_secconf='" & sCodSector & "'"
    
    TxtOperacion = Trim(TxtOperacion)
    TxtDesOperacion = Trim(TxtDesOperacion)
    TxtOperacion = ""
    TxtDesOperacion = ""
    With frmBusqGeneral1
        Set .oParent = Me
        
        .sQuery = strSQL
        .Cargar_Datos
        .Caption = "Busqueda de Modulos"
        .DGridLista.Columns("Operacion").Width = 1000
        .DGridLista.Columns("Descripcion").Width = 2500
        
         Set rstAux = .DGridLista.ADORecordset

        .Show vbModal
        
        If Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtOperacion = Trim(rstAux!Operacion)
            TxtDesOperacion = Trim(rstAux!Descripcion)
            TxtPrendas.SetFocus
            Codigo = ""
        End If
     
    
    End With
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    
Exit Sub
End Sub


Private Sub TxtOperacion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Call BUSCA_OPERACION
End If
End Sub

Private Sub TxtPrendas_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
 FunctButt1.SetFocus
 Else
 SoloNumeros TxtPrendas, KeyAscii, False

 End If
End Sub
