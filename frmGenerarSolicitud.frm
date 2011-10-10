VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Begin VB.Form frmGenerarSolicitud 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generar Solicitud"
   ClientHeight    =   2595
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7275
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2595
   ScaleWidth      =   7275
   StartUpPosition =   1  'CenterOwner
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   2430
      TabIndex        =   13
      Top             =   2040
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmGenerarSolicitud.frx":0000
      Orientacion     =   0
      Style           =   1
      Language        =   1
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.Frame fraFabricaNP 
      Caption         =   "Generar Solicitud"
      Height          =   1995
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7185
      Begin VB.TextBox txtTalla 
         Height          =   285
         Left            =   1260
         MaxLength       =   5
         TabIndex        =   14
         Top             =   1230
         Width           =   855
      End
      Begin VB.TextBox txtNroPrendas 
         Height          =   285
         Left            =   1170
         MaxLength       =   5
         TabIndex        =   11
         Top             =   1590
         Width           =   1935
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   285
         Left            =   1440
         TabIndex        =   7
         Top             =   240
         Width           =   330
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   1770
         TabIndex        =   6
         Top             =   240
         Width           =   5310
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   840
         MaxLength       =   5
         TabIndex        =   5
         Top             =   240
         Width           =   585
      End
      Begin VB.TextBox TxtOP 
         Height          =   285
         Left            =   840
         MaxLength       =   5
         TabIndex        =   4
         Top             =   570
         Width           =   915
      End
      Begin VB.TextBox txtEstilo 
         Height          =   285
         Left            =   1770
         TabIndex        =   3
         Top             =   570
         Width           =   5310
      End
      Begin VB.TextBox txtNomPresentacion 
         Height          =   285
         Left            =   1770
         TabIndex        =   2
         Top             =   870
         Width           =   5310
      End
      Begin VB.TextBox txtCodPresentacion 
         Height          =   285
         Left            =   1380
         MaxLength       =   5
         TabIndex        =   1
         Top             =   870
         Width           =   375
      End
      Begin VB.Label Label4 
         Caption         =   "Talla"
         Height          =   255
         Left            =   210
         TabIndex        =   15
         Top             =   1230
         Width           =   975
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nro Prendas"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   1635
         Width           =   885
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   285
         Width           =   525
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "NP"
         Height          =   195
         Left            =   180
         TabIndex        =   9
         Top             =   615
         Width           =   225
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Presentacion"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   915
         Width           =   930
      End
   End
End
Attribute VB_Name = "frmGenerarSolicitud"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call Guardar
    Case "CANCELAR"
        Call Unload(Me)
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

Private Sub cmdBuscaFabrica_Click()
Call Me.BUSCA_FABRICA(3)
End Sub

Private Sub txtNroSolicitud_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtNroSolicitud, KeyAscii, False, 0, 7)
End Sub

Private Sub txtNroPrendas_KeyPress(KeyAscii As Integer)
    Call SoloNumeros(txtNroPrendas, KeyAscii, False, 0, 7)
End Sub


Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    Dim sCod_Fabrica As String

        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        sCod_Fabrica = DevuelveCampo(strSQL, cCONNECT)

        TxtOP.Text = Format(Trim(TxtOP.Text), "00000")
        If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & sCod_Fabrica & "' AND cod_ordpro = '" & TxtOP.Text & "'", cCONNECT) > 0 Then
            strSQL = "SELECT cod_fabrica FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "'"
            Me.txtEstilo.Text = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica= '" & DevuelveCampo(strSQL, cCONNECT) & "' AND a.Cod_OrdPro = '" & TxtOP.Text & "'", cCONNECT)
            Me.txtCodPresentacion.SetFocus
        Else
            MsgBox "Codigo de " & Label3.Caption & " no existe", vbInformation, Me.Caption
        End If
    End If
End Sub

Public Sub BUSCA_FABRICA(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_FABRICA WHERE Abr_Fabrica = '" & Trim(Me.txtAbr_Fabrica.Text) & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral1
                    Dim Rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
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
                    Set Rs = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.TxtOP.SetFocus
End Sub

Private Sub txtCodPresentacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If TxtOP = "" Then
        MsgBox "Debe Ingresar la NP ", vbInformation, Me.Caption
        TxtOP.SetFocus
      Else
        Busca_Presentacion (1)
      End If
    End If
End Sub

Private Sub Busca_Presentacion(tipo As Integer)
    Dim oTipo As New frmBusqGeneral1
    Dim Rs As New ADODB.Recordset
    Dim sCod_FabricaA As String
    
    Set oTipo.oParent = Me
    
    sCod_FabricaA = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
    
    oTipo.sQuery = "es_muestra_presentaciones_ordpro  '" & sCod_FabricaA & "','" & TxtOP & "'"
    
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtCodPresentacion.Text = Codigo
        txtNomPresentacion.Text = Descripcion
        txtTalla.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
    
    'FBBuscar.SetFocus
End Sub

Public Sub Busca_Talla()
    Dim oTipo As New frmBusqGeneral1
    Dim Rs As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    Dim sCod_Fabrica As String
    sCod_Fabrica = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
    
    oTipo.sQuery = "exec SM_BUSCA_TALLAS_PRESENTACIONES_OP '" & sCod_Fabrica & "','" & TxtOP & "','" & txtCodPresentacion & "'"
    
    oTipo.Cargar_Datos
    oTipo.Show 1
    If Codigo <> "" Then
        txtTalla.Text = Codigo
        txtNroPrendas.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
    
    'FBBuscar.SetFocus
End Sub

Private Sub txtTalla_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Busca_Talla
        'Me.txtPrendas.SetFocus
    End If
End Sub

Sub Guardar()
    On Error GoTo Salvar_DatosErr
    Screen.MousePointer = vbHourglass
    Dim sCod_Fabrica As String
    sCod_Fabrica = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
    
    strSQL = "EXEC Ac_Actualiza_Solicitud_Generacion_Prendas 'I', 0 ,'" & sCod_Fabrica & "', '" & TxtOP & "','" & txtCodPresentacion & "' ,'" & txtTalla.Text & "'," & txtNroPrendas.Text & ",'" & vusu & "' ,'" & ComputerName & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    Screen.MousePointer = vbDefault
    Unload Me
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub
