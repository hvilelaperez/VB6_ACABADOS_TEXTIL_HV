VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmCajaPreDespacho2 
   Caption         =   "Form1"
   ClientHeight    =   3225
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8250
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   8250
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FraCaja1 
      Height          =   1215
      Left            =   2400
      TabIndex        =   7
      Top             =   600
      Visible         =   0   'False
      Width           =   3375
      Begin VB.TextBox txtPrendas1 
         Height          =   300
         Left            =   1320
         TabIndex        =   8
         Top             =   300
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt4 
         Height          =   420
         Left            =   600
         TabIndex        =   9
         Top             =   720
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~4~~0~True~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
      Begin VB.Label Label2 
         Caption         =   "Nº Prendas"
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   2400
      TabIndex        =   2
      Top             =   600
      Visible         =   0   'False
      Width           =   3375
      Begin VB.TextBox txtPrendas 
         Height          =   300
         Left            =   1320
         TabIndex        =   3
         Top             =   300
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   420
         Left            =   600
         TabIndex        =   4
         Top             =   720
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   "0~0~GRABAR~True~True~&Grabar~0~0~4~~0~True~False~&Grabar~~1~0~CANCELAR~True~True~&Cancelar~0~0~3~~0~False~True~&Cancelar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Prendas"
         Height          =   255
         Left            =   360
         TabIndex        =   5
         Top             =   360
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2625
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   6945
      _ExtentX        =   12250
      _ExtentY        =   4630
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      HoldSortSettings=   -1  'True
      DefaultGroupMode=   1
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmCajaPreDespacho2.frx":0000
      Column(2)       =   "frmCajaPreDespacho2.frx":00C8
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCajaPreDespacho2.frx":016C
      FormatStyle(2)  =   "frmCajaPreDespacho2.frx":02A4
      FormatStyle(3)  =   "frmCajaPreDespacho2.frx":0354
      FormatStyle(4)  =   "frmCajaPreDespacho2.frx":0408
      FormatStyle(5)  =   "frmCajaPreDespacho2.frx":04E0
      FormatStyle(6)  =   "frmCajaPreDespacho2.frx":0598
      FormatStyle(7)  =   "frmCajaPreDespacho2.frx":0678
      FormatStyle(8)  =   "frmCajaPreDespacho2.frx":0724
      ImageCount      =   0
      PrinterProperties=   "frmCajaPreDespacho2.frx":07D4
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2145
      Left            =   7000
      TabIndex        =   1
      Top             =   240
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   3784
      Custom          =   $"frmCajaPreDespacho2.frx":09AC
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
   Begin FunctionsButtons.FunctButt FunctButt3 
      Height          =   525
      Left            =   0
      TabIndex        =   6
      Top             =   2640
      Width           =   4560
      _ExtentX        =   8043
      _ExtentY        =   926
      Custom          =   $"frmCajaPreDespacho2.frx":0AAE
      Orientacion     =   0
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   500
      ControlSeparator=   40
   End
End
Attribute VB_Name = "frmCajaPreDespacho2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sID As String
Public sCod_Fabrica As String
Public sCod_OrdPro As String
Public sCod_Present As String
Public sCod_Talla As String
Public sNum_Prendas As String


Private Sub Form_Load()
    Buscar
    If sID = "1" Then
        FunctButt1.Visible = False
        FunctButt3.Visible = True
    Else
        FunctButt1.Visible = True
        FunctButt3.Visible = False
    End If
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
Select Case UCase(Trim(ActionName))
        Case "ADICIONAR": Call Adicionar
                          Call Buscar
                         
        Case "MODIFICAR": Call Modificar
        Case "ELIMINAR": i = GridEX1.Row
                         Call ELIMINAR
                         Call Buscar
                         Frame1.Visible = False
                         GridEX1.Row = i
        Case "SALIR": Unload Me
    End Select
End Sub

Sub Modificar()
On Error GoTo Err_Modificar
    If GridEX1.RowCount > 0 Then
        Frame1.Visible = True
        'FraCaja1.Visible = True
        sCod_Fabrica = Trim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
        sCod_OrdPro = Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index))
        sCod_Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
        sCod_Talla = Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index))
        txtPrendas.Text = Trim(GridEX1.Value(GridEX1.Columns("num_prendas").Index))
    Else
        MsgBox "No hay registros para modificar", vbInformation
    End If
Exit Sub
Err_Modificar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Modificar"
End Sub

Sub Modificar1()
On Error GoTo Err_Modificar
    If GridEX1.RowCount > 0 Then
        'Frame1.Visible = True
        FraCaja1.Visible = True
        sCod_Fabrica = Trim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
        sCod_OrdPro = Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index))
        sCod_Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
        sCod_Talla = Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index))
        txtPrendas1.Text = Trim(GridEX1.Value(GridEX1.Columns("num_prendas").Index))
    Else
        MsgBox "No hay registros para modificar", vbInformation
    End If
Exit Sub
Err_Modificar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Modificar"
End Sub

Sub ELIMINAR()
On Error GoTo Err_Eliminar
    If GridEX1.RowCount > 0 Then
        sCod_Fabrica = Trim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
        sCod_OrdPro = Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index))
        sCod_Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
        sCod_Talla = Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index))
        If (MsgBox("¿Esta seguro que desea eliminar el registro?", vbYesNo, "Eliminar")) = vbYes Then
            strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'D','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "',''"
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Registro eliminado", vbInformation
        End If
    Else
        MsgBox "No hay registros para Eliminar", vbInformation
    End If
Exit Sub
Err_Eliminar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Eliminar"
End Sub

Sub ELIMINAR1()
On Error GoTo Err_Eliminar
    If GridEX1.RowCount > 0 Then
        sCod_Fabrica = Trim(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
        sCod_OrdPro = Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index))
        sCod_Present = Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index))
        sCod_Talla = Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index))
        If (MsgBox("¿Esta seguro que desea eliminar el registro?", vbYesNo, "Eliminar")) = vbYes Then
            'strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'D','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "',''"
            'strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'D','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "',''"
            strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_MODIFICA_PRENDAS_CARGA_INICIAL '" & sID & "','I','" & Trim(sCod_Fabrica) & "','" & Trim(sCod_OrdPro) & "','" & sCod_Present & "','" & sCod_Talla & "',''"
            ExecuteSQL cCONNECT, strSQL
            MsgBox "Registro eliminado", vbInformation
        End If
    Else
        MsgBox "No hay registros para Eliminar", vbInformation
    End If
Exit Sub
Err_Eliminar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Eliminar"
End Sub

Sub Adicionar()
On Error GoTo Err_Adicionar
    frmCajaPreDespacho3.sID = sID
    frmCajaPreDespacho3.Show 1
Exit Sub
Err_Adicionar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Adicionar"
End Sub

Sub Adicionar1()
On Error GoTo Err_Adicionar
    frmCajaPreDespacho4.sID = sID
    frmCajaPreDespacho4.Show 1
Exit Sub
Err_Adicionar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Adicionar"
End Sub

Public Sub Buscar()
On Error GoTo Err_Buscar
Dim i As Integer
i = GridEX1.Row
strSQL = "EXEC CF_SEL_CAJA_PRE_DESPACHO_DETALLE " & sID
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.Columns("Descripcion").Width = 4000
'GridEX1.Columns("Tiempo_Estandar").Width = 2800
'GridEX1.FrozenColumns = 3



GridEX1.Columns("cod_fabrica").Caption = "Fabrica"
GridEX1.Columns("cod_fabrica").Width = 900

GridEX1.Columns("cod_ordpro").Caption = "OP"
GridEX1.Columns("cod_ordpro").Width = 900

GridEX1.Columns("cod_present").Caption = "Cod.Present"
GridEX1.Columns("cod_present").Width = 900

GridEX1.Columns("des_present").Caption = "Des.Present"
GridEX1.Columns("des_present").Width = 900

GridEX1.Columns("cod_talla").Caption = "Talla"
GridEX1.Columns("cod_talla").Width = 900

GridEX1.Columns("num_prendas").Caption = "Prendas"
GridEX1.Columns("num_prendas").Width = 900



GridEX1.Row = i
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Caja Pre Despacho"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "GRABAR": i = GridEX1.Row
        
                            Call Grabar(Trim(txtPrendas.Text))
                            Call Buscar
                            GridEX1.Row = i
                            Frame1.Visible = False
        Case "CANCELAR": Frame1.Visible = False
    End Select
End Sub

Sub Grabar(prendas As String)
On Error GoTo Err_Buscar
        'strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'U','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "','" & Trim(txtPrendas) & "'"
        strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'U','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "','" & prendas & "'"
        ExecuteSQL cCONNECT, strSQL
        MsgBox "Registro Modificado", vbInformation
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub




Sub Grabar1(prendas As String)
On Error GoTo Err_Buscar
        'strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'U','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "','" & Trim(txtPrendas) & "'"
        'strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_DETALLE 'U','" & sID & "','" & sCod_Fabrica & "','" & sCod_OrdPro & "','" & sCod_Present & "','" & sCod_Talla & "','" & prendas & "'"
        strSQL = "EXEC CF_MAN_CAJA_PRE_DESPACHO_MODIFICA_PRENDAS_CARGA_INICIAL '" & sID & "','I','" & Trim(sCod_Fabrica) & "','" & Trim(sCod_OrdPro) & "','" & sCod_Present & "','" & sCod_Talla & "','" & prendas & "'"
        ExecuteSQL cCONNECT, strSQL
        MsgBox "Registro Modificado", vbInformation
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
    Select Case UCase(Trim(ActionName))
        Case "ADICIONAR": Call Adicionar1
                          Call Buscar
        Case "MODIFICAR": Call Modificar1
        Case "ELIMINAR": i = GridEX1.Row
                         Call ELIMINAR1
                         Call Buscar
                         'Frame1.Visible = False
                         FraCaja1.Visible = False
                         GridEX1.Row = i
        Case "SALIR": Unload Me
    End Select
End Sub

Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "GRABAR": i = GridEX1.Row
                            Call Grabar1(Trim(txtPrendas1.Text))
                            Call Buscar
                            GridEX1.Row = i
                            'Frame1.Visible = False
                            FraCaja1.Visible = False
        Case "CANCELAR": FraCaja1.Visible = False
    End Select
End Sub
