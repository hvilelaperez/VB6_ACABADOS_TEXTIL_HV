VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTransferAcabados_Repro 
   Caption         =   "Reprocesos Transfer"
   ClientHeight    =   6660
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10740
   LinkTopic       =   "Form1"
   ScaleHeight     =   6660
   ScaleWidth      =   10740
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   735
      Left            =   2760
      TabIndex        =   33
      Top             =   5880
      Width           =   5295
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   510
         Left            =   120
         TabIndex        =   34
         Top             =   120
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   900
         Custom          =   $"FrmTransferAcabados_Repro.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
   End
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      Height          =   1935
      Left            =   120
      TabIndex        =   12
      Top             =   360
      Width           =   10455
      Begin VB.Frame Frame6 
         BorderStyle     =   0  'None
         Height          =   855
         Left            =   1320
         TabIndex        =   24
         Top             =   1080
         Visible         =   0   'False
         Width           =   6615
         Begin VB.TextBox txtNom_Fabrica 
            BackColor       =   &H00E0E0E0&
            Height          =   300
            Left            =   1800
            Locked          =   -1  'True
            TabIndex        =   29
            Top             =   120
            Width           =   4815
         End
         Begin VB.TextBox txtNomTrabajador 
            Height          =   300
            Left            =   1800
            TabIndex        =   28
            Top             =   480
            Width           =   4815
         End
         Begin VB.TextBox txtCodTrabajador 
            Height          =   300
            Left            =   1200
            MaxLength       =   4
            TabIndex        =   27
            Top             =   480
            Width           =   615
         End
         Begin VB.TextBox txtTipTrabajador 
            Height          =   300
            Left            =   840
            MaxLength       =   1
            TabIndex        =   26
            Text            =   "O"
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox txtCod_Fabrica 
            Height          =   300
            Left            =   840
            TabIndex        =   25
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label6 
            Caption         =   "Trabajador"
            Height          =   255
            Left            =   0
            TabIndex        =   31
            Top             =   540
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Fábrica"
            Height          =   255
            Left            =   0
            TabIndex        =   30
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame5 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   1320
         TabIndex        =   18
         Top             =   650
         Visible         =   0   'False
         Width           =   6615
         Begin VB.TextBox txtCliente 
            BackColor       =   &H00E0E0E0&
            Height          =   300
            Left            =   1680
            Locked          =   -1  'True
            TabIndex        =   21
            Top             =   120
            Width           =   3015
         End
         Begin VB.TextBox txtPO 
            BackColor       =   &H00E0E0E0&
            Height          =   300
            Left            =   5280
            Locked          =   -1  'True
            TabIndex        =   20
            Top             =   120
            Width           =   1335
         End
         Begin VB.TextBox txtCodOP 
            Height          =   300
            Left            =   0
            MaxLength       =   5
            TabIndex        =   19
            Top             =   120
            Width           =   855
         End
         Begin VB.Label Label5 
            Caption         =   "Cliente"
            Height          =   255
            Left            =   1080
            TabIndex        =   23
            Top             =   165
            Width           =   495
         End
         Begin VB.Label Label4 
            Caption         =   "PO"
            Height          =   255
            Left            =   4920
            TabIndex        =   22
            Top             =   165
            Width           =   375
         End
      End
      Begin VB.Frame Frame4 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   1320
         TabIndex        =   16
         Top             =   120
         Width           =   2535
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   375
            Left            =   0
            TabIndex        =   17
            Top             =   120
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   661
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   59506689
            CurrentDate     =   40966
         End
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Trabajador"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   1350
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "OP"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   850
         Width           =   855
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Fecha"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   825
         Left            =   8520
         TabIndex        =   32
         Top             =   600
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   1455
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~4~~0~Verdadero~Falso~&Buscar~"
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1500
         ControlHeigth   =   800
         ControlSeparator=   40
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   3120
      TabIndex        =   0
      Top             =   3120
      Visible         =   0   'False
      Width           =   4695
      Begin VB.TextBox txtDesInspeccion 
         Height          =   300
         Left            =   1920
         TabIndex        =   6
         Top             =   240
         Width           =   2655
      End
      Begin VB.TextBox txtTipInspeccion 
         Height          =   300
         Left            =   1440
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox txtCodTrabajadorM 
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   5760
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   240
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox txtCalidad 
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   5760
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   600
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.TextBox txtNomTrabajadorM 
         BackColor       =   &H00E0E0E0&
         Height          =   300
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtPrendas 
         Height          =   300
         Left            =   1440
         TabIndex        =   1
         Top             =   600
         Width           =   1815
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   420
         Left            =   1200
         TabIndex        =   7
         Top             =   1020
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   741
         Custom          =   $"FrmTransferAcabados_Repro.frx":012C
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   400
         ControlSeparator=   40
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo Inspección"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   315
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "Calidad"
         Height          =   255
         Left            =   4680
         TabIndex        =   10
         Top             =   660
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label7 
         Caption         =   "Trabajador"
         Height          =   255
         Left            =   4680
         TabIndex        =   9
         Top             =   300
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Nº Prendas"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   975
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3375
      Left            =   120
      TabIndex        =   35
      Top             =   2400
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   5953
      Version         =   "2.0"
      AllowRowSizing  =   -1  'True
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AutomaticArrange=   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "FrmTransferAcabados_Repro.frx":01C7
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "FrmTransferAcabados_Repro.frx":0519
      Column(2)       =   "FrmTransferAcabados_Repro.frx":05E1
      FormatStylesCount=   8
      FormatStyle(1)  =   "FrmTransferAcabados_Repro.frx":0685
      FormatStyle(2)  =   "FrmTransferAcabados_Repro.frx":07BD
      FormatStyle(3)  =   "FrmTransferAcabados_Repro.frx":086D
      FormatStyle(4)  =   "FrmTransferAcabados_Repro.frx":0921
      FormatStyle(5)  =   "FrmTransferAcabados_Repro.frx":09F9
      FormatStyle(6)  =   "FrmTransferAcabados_Repro.frx":0AB1
      FormatStyle(7)  =   "FrmTransferAcabados_Repro.frx":0B91
      FormatStyle(8)  =   "FrmTransferAcabados_Repro.frx":1049
      ImageCount      =   1
      ImagePicture(1) =   "FrmTransferAcabados_Repro.frx":1495
      PrinterProperties=   "FrmTransferAcabados_Repro.frx":17E7
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   240
      Top             =   6000
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "REPROCESOS TRANSFER"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   10575
   End
End
Attribute VB_Name = "FrmTransferAcabados_Repro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Fecha As String
Dim vOpcion As String
Public sCod_Fabrica As String

Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        FunctButt1.SetFocus
    End If
End Sub

Private Sub Form_Load()
On Error GoTo Err_Buscar
    DTPicker1.Value = Date
    FunctButt2.FunctionsUser = get_botones1(Me, vper, vemp, Me.Name)
    
    VerificaFabrica txtCod_Fabrica, txtNom_Fabrica
    
    If txtCod_Fabrica.Enabled = False Then
        'SendKeys "{TAB}"
        'txtCodTurno.SetFocus
    End If
    vOpcion = 1
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Fecha"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Call Buscar
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
    Case "ADICIONAR": FrmTransferAcabados_Repro_Det.DTPicker1 = DTPicker1
                      FrmTransferAcabados_Repro_Det.Show 1
                      If Trim(FrmTransferAcabados_Repro_Det.Fecha) <> "" Then
                            DTPicker1.Value = FrmTransferAcabados_Repro_Det.Fecha
                      End If
                      Call Buscar
                     
    Case "MODIFICAR":   txtPrendas.Text = ""
                        Call Modificar
                        
    Case "ELIMINAR": Call ELIMINAR
                     Call Buscar
    Case "SALIR"
        Unload Me
  End Select
End Sub

Sub Modificar()

    If GridEX1.RowCount > 0 Then
        Frame1.Visible = True
        Fecha = Trim(GridEX1.Value(GridEX1.Columns("fec_produccion").Index))
        secuencia = Trim(GridEX1.Value(GridEX1.Columns("secuencia").Index))
        'txtCodTrabajadorM.Text = Trim(GridEX1.Value(GridEX1.Columns("codigo").Index))
        'txtNomTrabajadorM.Text = Trim(GridEX1.Value(GridEX1.Columns("nombre_trabajador").Index))
        txtPrendas.Text = Trim(GridEX1.Value(GridEX1.Columns("num_prendas").Index))
        txtTipInspeccion.Text = Trim(GridEX1.Value(GridEX1.Columns("Tip_Inspeccion").Index))
        txtDesInspeccion.Text = Trim(GridEX1.Value(GridEX1.Columns("inspeccion").Index))
        'txtcalidad.Text = Trim(GridEX1.Value(GridEX1.Columns("calidad").Index))
        txtTipInspeccion.SetFocus
        
        Frame2.Enabled = False
        Frame3.Enabled = False
        GridEX1.Enabled = False
    Else
        MsgBox "No hay registros para modificar", vbInformation
    End If
End Sub


Sub Buscar()
On Error GoTo Err_Buscar
i = GridEX1.Row
strSQL = "EXEC TR_SM_MUESTRA_PRODUCCION_TRANSFER_REPROCESOS '" & vOpcion & "','" & DTPicker1.Value & "','" & Trim(txtCodOP.Text) & "','" & Trim(txtCod_Fabrica.Text) & "','" & Trim(txtTipTrabajador.Text) & "','" & Trim(txtCodTrabajador.Text) & "'"

Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
   
    'GridEX1.ColumnHeaderHeight = 500
    GridEX1.Columns("fec_produccion").Caption = "Fecha"
    GridEX1.Columns("fec_produccion").Width = 1000
    GridEX1.Columns("fec_produccion").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("Secuencia").Caption = "Sec"
    GridEX1.Columns("Secuencia").Width = 400
    GridEX1.Columns("Secuencia").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("cod_fabrica").Visible = False
    GridEX1.Columns("cod_fabrica_trabajador").Visible = False
    GridEX1.Columns("cod_present").Visible = False
    GridEX1.Columns("Secuencia").Visible = False
    GridEX1.Columns("tip_inspeccion").Visible = False
    
    GridEX1.Columns("cod_ordpro").Caption = "OP"
    GridEX1.Columns("cod_ordpro").Width = 700
    GridEX1.Columns("cod_ordpro").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("cod_present").Caption = "Cod. Present."
    GridEX1.Columns("cod_present").Width = 1100
    GridEX1.Columns("cod_present").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("des_present").Caption = "Presentación"
    GridEX1.Columns("des_present").Width = 2000
    GridEX1.Columns("des_present").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("cod_talla").Caption = "Talla"
    GridEX1.Columns("cod_talla").Width = 700
    GridEX1.Columns("cod_talla").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("num_prendas").Caption = "Prendas"
    GridEX1.Columns("num_prendas").Width = 700
    GridEX1.Columns("num_prendas").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("des_turno").Caption = "Turno"
    GridEX1.Columns("des_turno").Width = 700
    GridEX1.Columns("des_turno").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("inspeccion").Caption = "Inspección"
    GridEX1.Columns("inspeccion").Width = 1200
    GridEX1.Columns("inspeccion").HeaderAlignment = jgexAlignCenter
        
    GridEX1.Columns("codigo").Caption = "Código"
    GridEX1.Columns("codigo").Width = 700
    GridEX1.Columns("codigo").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Columns("nombre_trabajador").Caption = "Trabajador"
    GridEX1.Columns("nombre_trabajador").Width = 2400
    GridEX1.Columns("nombre_trabajador").HeaderAlignment = jgexAlignCenter
    
    GridEX1.Row = i
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Sub ELIMINAR()
    If GridEX1.RowCount > 0 Then
        If (MsgBox("¿Esta seguro que desea eliminar el registro?", vbYesNo, "Eliminar")) = vbYes Then
            strSQL = "EXEC TR_UP_MAN_PRODUCCION_TRANSFER_REPROCESOS 'D','" & Trim(GridEX1.Value(GridEX1.Columns("fec_produccion").Index)) & "','" & Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index)) & "'"
            ExecuteSQL cCONNECT, strSQL
            'MsgBox "Registro eliminado", vbInformation
        End If
    Else
        MsgBox "No hay registros para Eliminar", vbInformation
    End If
       
End Sub


Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case UCase(Trim(ActionName))
        Case "GRABAR":      Call Grabar
                            Call Buscar
                            Frame1.Visible = False
                            Frame2.Enabled = True
                            Frame3.Enabled = True
                            GridEX1.Enabled = True
                            
        Case "CANCELAR":    Frame1.Visible = False
                            Frame2.Enabled = True
                            Frame3.Enabled = True
                            GridEX1.Enabled = True
    End Select

End Sub

Sub Grabar()
On Error GoTo Err_Buscar
        strSQL = "EXEC TR_UP_MAN_PRODUCCION_TRANSFER_REPROCESOS 'U','" & _
                    Trim(GridEX1.Value(GridEX1.Columns("fec_produccion").Index)) & "','" & _
                    Trim(GridEX1.Value(GridEX1.Columns("Secuencia").Index)) & "','001','" & _
                    Trim(GridEX1.Value(GridEX1.Columns("cod_ordpro").Index)) & "','" & _
                    Trim(GridEX1.Value(GridEX1.Columns("cod_present").Index)) & "','" & _
                    Trim(GridEX1.Value(GridEX1.Columns("cod_talla").Index)) & "','','','" & _
                    Trim(txtPrendas.Text) & "','','" & Trim(txtTipInspeccion.Text) & "'"
        ExecuteSQL cCONNECT, strSQL
        'MsgBox "Registro Modificado", vbInformation
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Grabar"
End Sub


Private Sub Option1_Click(Index As Integer)
    If Index = 0 Then
        Frame4.Visible = True
        DTPicker1.SetFocus
        Frame5.Visible = False
        Frame6.Visible = False
        vOpcion = 1
    ElseIf Index = 1 Then
        Frame4.Visible = False
        Frame5.Visible = True
        txtCodOP.SetFocus
        Frame6.Visible = False
        vOpcion = 2
    Else
        Frame4.Visible = False
        Frame5.Visible = False
        Frame6.Visible = True
        If txtCod_Fabrica.Enabled Then
            txtCod_Fabrica.SetFocus
        Else
            txtCodTrabajador.SetFocus
        End If
        vOpcion = 3
    End If
End Sub

Private Sub Txtcod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCod_Fabrica.Text) = "" Then
            Call Me.BUSCA_FABRICA(3)
        Else
            Call Me.BUSCA_FABRICA(1)
        End If
    End If
End Sub

Private Sub txtCodTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtTipTrabajador.Text = UCase(txtTipTrabajador.Text)
        If Trim(txtTipTrabajador.Text) = "O" Or Trim(txtTipTrabajador.Text) = "E" Then
            Call BUSCATRABAJADOR(2)
        Else
            MsgBox "Tipo de trabajador debe ser O(Obrero) o E(Empleado) "
        End If
    End If
    Call SoloNumeros(txtCodTrabajador, KeyAscii, False, 0, 4)
End Sub

Private Sub txtDesInspeccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_INSPECCION(2)
    End If
End Sub

Private Sub txtNomTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCATRABAJADOR(3)
    End If
End Sub

Private Sub txtCodOP_KeyPress(KeyAscii As Integer)
On Error GoTo Err_Buscar
    If KeyAscii = 13 Then
        Call BuscaOP
    End If
    Call SoloNumeros(txtCodOP, KeyAscii, False, 0, 5)
    ComienzaInsp = True
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar"
End Sub

Public Sub BuscaOP()
Dim rstAux As ADODB.Recordset
    
        'Txtcod_Fabrica = "001"
        txtCodOP = Trim(txtCodOP)
        txtCodOP = Format(txtCodOP, "00000")
        
        strSQL = "SELECT a.Cod_PurOrd, b.Nom_Cliente " & _
                 "FROM ES_ORDPRO a, TG_CLIENTE b " & _
                 "WHERE a.Cod_Fabrica = '001' " & _
                 "AND   a.Cod_OrdPro = '" & txtCodOP & "' " & _
                 "AND   b.Cod_Cliente = a.Cod_Cliente"
        
        Set rstAux = CargarRecordSetDesconectado(strSQL, cCONNECT)
        If rstAux.RecordCount = 0 Then
            MsgBox "La Orden de Trabajo no Existe", vbCritical, "Orden de Trabajo"
            txtPO = ""
            txtCliente = ""
            txtCodOP.SetFocus
            'SelectionText (TxtCodOP)
            Set GridEX1.ADORecordset = Nothing
        Else
            rstAux.MoveFirst
            txtPO = rstAux!Cod_PurOrd
            txtCliente = rstAux!Nom_Cliente
            FunctButt1.SetFocus
        End If
End Sub

Private Sub txtPrendas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        FunctButt3.SetFocus
    End If
    Call SoloNumeros(Me.txtPrendas, KeyAscii, False, 0, 0)
End Sub

Private Sub VerificaFabrica(ByRef objFabrica As TextBox, ByRef objNombreFabrica As TextBox)
    Dim ssql As String
    Dim iRet As String
    
    ssql = "SELECT count(*) FROM TG_empresa "
    iRet = DevuelveCampo(ssql, cCONNECT)
    If iRet = 1 Then
        ssql = "SELECT ABr_Fabrica FROM TG_empresa "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Nom_Fabrica FROM TG_empresa "
        objNombreFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        objFabrica.Enabled = False
        objNombreFabrica.Enabled = False
        
        ssql = "SELECT Cod_Fabrica FROM TG_empresa "
        objFabrica.Text = DevuelveCampo(ssql, cCONNECT)
        
        ssql = "SELECT Cod_Fabrica FROM TG_empresa "
        Me.sCod_Fabrica = DevuelveCampo(ssql, cCONNECT)

        'Desopt "A"
        'optOrdProd.Value = True
        
    End If
End Sub

Public Sub BUSCA_FABRICA(Tipo As Integer)
    Dim strSQL As String
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT Nom_Fabrica as 'Descripción' FROM TG_empresa WHERE cod_Fabrica = '" & Format(Trim(Me.txtCod_Fabrica.Text), "000") & "' ORDER BY Abr_Fabrica"
                    Me.txtNom_Fabrica.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_empresa WHERE Nom_Fabrica LIKE '%" & Trim(Me.txtNom_Fabrica.Text) & "%' ORDER BY Abr_Fabrica"
                    Else
                        oTipo.sQuery = "SELECT cod_Fabrica as 'Código', Nom_Fabrica as 'Descripción' FROM TG_empresa ORDER BY Abr_Fabrica"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtCod_Fabrica.Text = Trim(Codigo)
                        Me.txtNom_Fabrica.Text = Trim(Descripcion)
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    Codigo = "": Descripcion = ""
    Me.txtCodTrabajador.SetFocus
End Sub

Sub BUSCATRABAJADOR(Tipo As Integer)
Dim oTipo As New frmBusqGeneral1
Dim RS As New ADODB.Recordset

Set oTipo.oParent = Me

If Tipo = 1 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador ='" & txtTipTrabajador.Text & "' and cod_FABRICA = '" & txtCod_Fabrica & "'"
ElseIf Tipo = 2 Then
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where tip_trabajador like '%" & txtTipTrabajador.Text & "%' and cod_trabajador like '%" & txtCodTrabajador.Text & "%' and cod_FABRICA = '" & txtCod_Fabrica & "'"
Else
    oTipo.sQuery = "select tip_trabajador as Tipo, cod_trabajador as Codigo, (LTRIM(RTRIM(apellido_paterno))  +  ' ' +  LTRIM(RTRIM(apellido_materno)) + ' ' + LTRIM(RTRIM(Nombre_trabajador))) as Nombre from tg_operario where apellido_paterno  +  apellido_materno + Nombre_trabajador like '%" & Trim(txtNomTrabajador.Text) & "%' and cod_FABRICA = '" & txtCod_Fabrica & "'"
End If

oTipo.Caption = "Buscar Trabajador"
oTipo.CARGAR_DATOS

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
    txtTipTrabajador.Text = Codigo
    txtCodTrabajador.Text = Descripcion
    txtNomTrabajador.Text = TipoAdd
    
    Codigo = "": Descripcion = "": TipoAdd = ""
    
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
    FunctButt1.SetFocus
Else
    MsgBox "No existe trabajador."
    Unload oTipo
    Set oTipo = Nothing
    Set RS = Nothing
    Me.txtCodTrabajador.SetFocus
End If
End Sub

Private Sub txtTipInspeccion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call BUSCA_INSPECCION(1)
    End If
End Sub

Private Sub txtTipTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtTipTrabajador = UCase(txtTipTrabajador)
        txtCodTrabajador.SetFocus
    End If
End Sub

Sub BUSCA_INSPECCION(Tipo As Integer)
On Error GoTo Err_Buscar

    Dim oTipo As New frmBusqGeneral1
    Dim RS As New ADODB.Recordset
    
    Set oTipo.oParent = Me
    
    If Tipo = 1 Then
        oTipo.sQuery = "select Tip_Proceso as Codigo, Des_Tipo_Proceso as Descripcion from TR_Tipo_Inspeccion where Tip_Proceso like '%" & txtTipInspeccion.Text & "%'"
    Else
        oTipo.sQuery = "select Tip_Proceso as Codigo, Des_Tipo_Proceso as Descripcion from TR_Tipo_Inspeccion where Des_Tipo_Proceso like '%" & txtDesInspeccion.Text & "%'"
    End If
    
    
    
    oTipo.Caption = "Buscar Inspección"
    oTipo.CARGAR_DATOS
    
    oTipo.DGridLista.Columns("Codigo").Width = 600
    oTipo.DGridLista.Columns("Descripcion").Width = 1000
    
    If oTipo.DGridLista.RowCount > 1 Then
        oTipo.Show vbModal
    Else
        Codigo = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("codigo").Index)
        Descripcion = oTipo.DGridLista.Value(oTipo.DGridLista.Columns("descripcion").Index)
    End If
    
    If Trim(Codigo) <> "" Then
        txtTipInspeccion.Text = Codigo
        txtDesInspeccion.Text = Descripcion
        
        Codigo = "": Descripcion = "": TipoAdd = ""
        
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
        txtPrendas.SetFocus
    Else
        txtTipInspeccion.Text = ""
        txtDesInspeccion.Text = ""
        txtTipInspeccion.SetFocus
        Unload oTipo
        Set oTipo = Nothing
        Set RS = Nothing
    End If
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Buscar Turno"
End Sub




