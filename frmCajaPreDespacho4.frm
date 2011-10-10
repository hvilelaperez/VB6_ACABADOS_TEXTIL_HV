VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCajaPreDespacho4 
   Caption         =   "Form1"
   ClientHeight    =   4455
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7050
   LinkTopic       =   "Form1"
   ScaleHeight     =   4455
   ScaleWidth      =   7050
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCodFabrica 
      Height          =   320
      Left            =   1080
      MaxLength       =   3
      TabIndex        =   4
      Top             =   120
      Width           =   735
   End
   Begin VB.TextBox txtDesFabrica 
      Height          =   320
      Left            =   1800
      TabIndex        =   3
      Top             =   120
      Width           =   3615
   End
   Begin VB.TextBox txtCodOP 
      Height          =   320
      Left            =   1080
      MaxLength       =   5
      TabIndex        =   2
      Top             =   480
      Width           =   735
   End
   Begin VB.TextBox txtDesOP 
      Height          =   320
      Left            =   1800
      TabIndex        =   1
      Top             =   480
      Visible         =   0   'False
      Width           =   3615
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   5880
      TabIndex        =   0
      Top             =   240
      Width           =   1095
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   2400
      TabIndex        =   5
      Top             =   3840
      Width           =   2280
      _ExtentX        =   4022
      _ExtentY        =   926
      Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~4~~0~True~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2700
      Left            =   0
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   960
      Width           =   6960
      _ExtentX        =   12277
      _ExtentY        =   4763
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      Options         =   8
      RecordsetType   =   1
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCajaPreDespacho4.frx":0000
      Column(2)       =   "frmCajaPreDespacho4.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCajaPreDespacho4.frx":016C
      FormatStyle(2)  =   "frmCajaPreDespacho4.frx":02A4
      FormatStyle(3)  =   "frmCajaPreDespacho4.frx":0354
      FormatStyle(4)  =   "frmCajaPreDespacho4.frx":0408
      FormatStyle(5)  =   "frmCajaPreDespacho4.frx":04E0
      FormatStyle(6)  =   "frmCajaPreDespacho4.frx":0598
      FormatStyle(7)  =   "frmCajaPreDespacho4.frx":0678
      FormatStyle(8)  =   "frmCajaPreDespacho4.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmCajaPreDespacho4.frx":07D4
   End
   Begin VB.Label Label2 
      Caption         =   "Fábrica"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   225
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "OP"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   585
      Width           =   615
   End
End
Attribute VB_Name = "frmCajaPreDespacho4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sID As String
Public codigo As String
Public descripcion As String

Private Sub Command1_Click()
    Call Buscar
End Sub

Private Sub Form_Load()
VerificaFabrica txtCodFabrica, txtDesFabrica
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_Fabrica "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT Cod_Fabrica FROM TG_Fabrica "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_Fabrica "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
    End If
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
 Select Case UCase(Trim(ActionName))
                                    
        Case "GRABAR": Call Grabar
                       
        Case "CANCELAR": Unload Me
    End Select
End Sub

Sub Buscar()
On Error GoTo Err_Buscar
    strSQL = "EXEC ES_MUESTRA_MATRIZ_COLOR_TALLA_OP '" & Trim(txtCodFabrica) & "','" & Trim(txtCodOP.Text) & "','1'"
                                            
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    GridEX1.Columns("COMBO").Width = 2500
    GridEX1.Columns("cod").Width = 600
    For i = 3 To GridEX1.Columns.Count
        GridEX1.Columns(i).Width = 600
    Next

Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Sub Grabar()
On Error GoTo Err_Buscar
Dim prendas As Integer
Dim Present As Integer
Dim Talla As String
If (MsgBox("¿Esta seguro?", vbYesNo, "Grabar")) = vbYes Then

    For i = 1 To GridEX1.RowCount
        GridEX1.Row = i
        For y = 3 To GridEX1.Columns.Count
            If Trim(GridEX1.Value(GridEX1.Columns(y).Index)) <> "" Then
                If Trim(GridEX1.Value(GridEX1.Columns(y).Index)) <> 0 Then
                    If Trim(GridEX1.Value(GridEX1.Columns(y).Index)) <> 99 Then
                        Present = GridEX1.Value(GridEX1.Columns(2).Index)
                        Talla = Mid(GridEX1.Columns(y).Caption, 4, Len(GridEX1.Columns(y).Caption) - 3)
                        prendas = GridEX1.Value(GridEX1.Columns(y).Index)
                        
                        '''strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'I','" & sID & "','" & Trim(txtCodFabrica) & "','" & Trim(txtCodOP) & "','" & Present & "','" & Talla & "','" & prendas & "'"
                        strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_MODIFICA_PRENDAS_CARGA_INICIAL '" & sID & "','I','" & Trim(txtCodFabrica) & "','" & Trim(txtCodOP) & "','" & Present & "','" & Talla & "','" & prendas & "'"
                        ExecuteSQL cCONNECT, strSQL
                    End If
                End If
            End If
        Next
    Next
    MsgBox "Datos Guardados Correctamente"
    Unload Me
'Var = gridex1.RowInde(e.RowIndex).Cells(n).Value
End If
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub


Private Sub txtCodFabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    KeyAscii = 0
    BuscaFabrica 1
    txtCodOP.SetFocus
End If
Call SoloNumeros(txtCodFabrica, KeyAscii, False, 0, 3)
End Sub

Public Sub BuscaFabrica(Opcion As Integer)
On Error GoTo Fin
Dim iCol As Long
    
    Txtcod_Fabrica = Trim(Txtcod_Fabrica)
    txtNom_Fabrica = Trim(txtNom_Fabrica)
    strSQL = "SELECT Cod_Fabrica, Nom_Fabrica FROM TG_FABRICA WHERE "
    
    Select Case Opcion
    Case 1: strSQL = strSQL & "Cod_Fabrica like '%" & Trim(txtCodFabrica) & "%'"
    Case 2: strSQL = strSQL & "Nom_Fabrica like '%" & Trim(txtDesFabrica) & "%'"
    End Select
    strSQL = strSQL & " ORDER BY Cod_Fabrica"
    
    
  
    
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        .Caption = "Selccionar Version"
        codigo = ".."
        Set rstAux = .DGridLista.ADORecordset
        
        .DGridLista.Columns("Cod_Fabrica").Caption = "Version"
        .DGridLista.Columns("Cod_Fabrica").Width = 700
        .DGridLista.Columns("Nom_Fabrica").Caption = "Nombre"
        .DGridLista.Columns("Nom_Fabrica").Width = 5000
        For iCol = 3 To .DGridLista.Columns.Count
            .DGridLista.Columns(iCol).Visible = False
        Next iCol
        
        If Trim(txtCodFabrica.Text) = "" Then
            If rstAux.RecordCount > 0 Then .Show vbModal
        End If
        
        Txtcod_Fabrica = ""
        txtNom_Fabrica = ""
        
        If codigo <> "" And rstAux.RecordCount > 0 Then
            txtCodFabrica = Trim(rstAux!cod_fabrica)
            txtDesFabrica = Trim(rstAux!Nom_Fabrica)
        End If
    End With
    codigo = "": descripcion = ""
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Fin:
On Error Resume Next
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Busca Fabrica (" & Opcion & ")"
End Sub

Private Sub txtCodOP_KeyPress(KeyAscii As Integer)
    Dim i As Integer
    If KeyAscii = "13" Then
            If IsNumeric(txtCodOP.Text) And Len(RTrim(txtCodOP.Text)) > 0 Then
                txtCodOP.Text = Format(txtCodOP, "00000")
            End If
            
            If Not ExisteCampo("cod_ordpro", "es_ordpro", Trim(txtCodOP.Text), cCONNECT) Then
                MsgBox "Op Inválida o Inexistente "
                'SelectionText txtCodOP
                txtCodOP.SetFocus
                Exit Sub
            Else
                'lstOps.AddItem TxtNp
'                txtCodOP.Text = ""
'                txtCodOP.SetFocus
            Command1.SetFocus
            End If
    End If
    Call SoloNumeros(txtCodOP, KeyAscii, False, 0, 5)
    
End Sub


Private Sub GridEX1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case 48 To 57
    
    Case 8  'BackSpace
    Case 13
        'FunctButt1.SetFocus
    Case Else
        KeyAscii = 0
    End Select
    
End Sub

Private Sub GridEX1_KeyUp(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
    Case 13
        If KeyCode = 0 Then
            'MsgBox "dd"
        End If
        FunctButt2.SetFocus
    End Select
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    Dim col As Integer

    If GridEX1.col < 3 Then
        GridEX1.AllowEdit = False
    Else
        GridEX1.AllowEdit = True
    End If
End Sub

Private Sub txtDesFabrica_KeyPress(KeyAscii As Integer)
If KeyAscii = "13" Then
    KeyAscii = 0
    BuscaFabrica 2
    txtCodOP.SetFocus
End If
End Sub


