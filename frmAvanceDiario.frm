VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAvanceDiario 
   Caption         =   "Avance Diario"
   ClientHeight    =   6015
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11115
   LinkTopic       =   "Form1"
   ScaleHeight     =   6015
   ScaleWidth      =   11115
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Lectura de Tickets"
      Height          =   1815
      Left            =   2370
      TabIndex        =   6
      Top             =   2400
      Visible         =   0   'False
      Width           =   6375
      Begin VB.TextBox txtbarra 
         Height          =   285
         Left            =   1160
         TabIndex        =   9
         Top             =   720
         Width           =   4050
      End
      Begin VB.TextBox txtNombre_modulo 
         Height          =   285
         Left            =   1920
         TabIndex        =   8
         Top             =   360
         Width           =   4050
      End
      Begin VB.TextBox txtCod_modulo 
         Height          =   285
         Left            =   1160
         TabIndex        =   7
         Top             =   360
         Width           =   720
      End
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   1800
         TabIndex        =   10
         Top             =   1140
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmAvanceDiario.frx":0000
         Orientacion     =   0
         Style           =   1
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Tickets :"
         Height          =   195
         Left            =   240
         TabIndex        =   12
         Top             =   765
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Modulo  :"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   405
         Width           =   660
      End
   End
   Begin VB.Frame FraBuscar 
      Caption         =   "Buscar por:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10530
      Begin FunctionsButtons.FunctButt FBBuscar 
         Height          =   495
         Left            =   9120
         TabIndex        =   3
         Top             =   120
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   873
         Custom          =   "0~0~BUSCAR~Verdadero~Verdadero~&Buscar~0~0~1~~0~Falso~Falso~&Buscar~"
         Orientacion     =   1
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   345
         Left            =   1200
         TabIndex        =   5
         Top             =   360
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   609
         _Version        =   393216
         Format          =   19398657
         CurrentDate     =   39833
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fecha"
         Height          =   195
         Left            =   600
         TabIndex        =   4
         Top             =   360
         Width           =   450
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4920
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   8678
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmAvanceDiario.frx":0097
      Column(2)       =   "frmAvanceDiario.frx":015F
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmAvanceDiario.frx":0203
      FormatStyle(2)  =   "frmAvanceDiario.frx":033B
      FormatStyle(3)  =   "frmAvanceDiario.frx":03EB
      FormatStyle(4)  =   "frmAvanceDiario.frx":049F
      FormatStyle(5)  =   "frmAvanceDiario.frx":0577
      FormatStyle(6)  =   "frmAvanceDiario.frx":062F
      ImageCount      =   0
      PrinterProperties=   "frmAvanceDiario.frx":070F
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   3510
      Left            =   9840
      TabIndex        =   1
      Top             =   1200
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   6191
      Custom          =   $"frmAvanceDiario.frx":08E7
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAvanceDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public sCodSector As String
Public strSQL As String
Public sOperacion As String
Public Codigo As String, Descripcion As String


Private Sub FBBuscar_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
BUSCAR
End Sub

Private Sub Form_Load()

    Dim sSeguridad As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    FunctButt2.FunctionsUser = sSeguridad
    
    
dtpFecha.Value = Date
End Sub

Public Sub BUSCAR()
On Error GoTo Err_Buscar
strSQL = "EXEC Cf_Up_Man_Avance_Diario_Operaciones_Sectores 'V','" & sCodSector & "','" & dtpFecha.Value & "'"
                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
GridEX1.Columns("Nom_Cliente").Width = 1800
GridEX1.Columns("cod_fabrica").Width = 1000
GridEX1.Columns("op").Width = 1000
GridEX1.Columns("estilo_cliente").Width = 1500
GridEX1.Columns("sector").Width = 1000
GridEX1.Columns("cod_modulo").Width = 900
GridEX1.Columns("num_prendas").Width = 1200
GridEX1.Columns("operacion").Width = 800
'GridEX1.FrozenColumns = 3
    
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub



Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
Dim vCod_Modulo As String
Dim vDes_Modulo As String
Dim vCod_Fabrica As String
Dim vAbr_Fabrica As String
Dim vDes_Fabrica As String
Dim vCod_OrdPro As String
Dim vDes_OrdPro As String
Dim vCodOperacion As String
Dim vDesOperacion As String


  
  Case "ADICIONAR"
  
        Load frmOpeDiarioSectores
        frmOpeDiarioSectores.sAccion = "I"
        frmOpeDiarioSectores.lblNP.Caption = DevuelveCampo("SELECT tipo_orden FROM dbo.TG_CONTROL", cCONNECT)
        frmOpeDiarioSectores.sCodSector = sCodSector
        frmOpeDiarioSectores.sOperacion = sOperacion
        frmOpeDiarioSectores.sfecha = dtpFecha.Value
        frmOpeDiarioSectores.Caption = "Adicionar Avance Diario Sector Operaciones"
        frmOpeDiarioSectores.Show 1
        BUSCAR
        Set frmOpeDiarioSectores = Nothing
        
 Case "MODIFICAR"
   Dim vcod As String, fnuevo As Boolean
        
        Load frmOpeDiarioSectores
        frmOpeDiarioSectores.sAccion = "U"
        frmOpeDiarioSectores.sCodSector = sCodSector
        frmOpeDiarioSectores.sOperacion = sOperacion
        frmOpeDiarioSectores.lblNP.Caption = DevuelveCampo("SELECT tipo_orden FROM dbo.TG_CONTROL", cCONNECT)
        frmOpeDiarioSectores.TxtCodModulo = Trim$(GridEX1.Value(GridEX1.Columns("Cod_Modulo").Index))
        vCod_Modulo = Trim$(GridEX1.Value(GridEX1.Columns("Cod_Modulo").Index))
        vDes_Modulo = DevuelveCampo("SELECT Descripcion FROM dbo.Ac_Modulos_Produccion WHERE Cod_Modulo='" & vCod_Modulo & "'", cCONNECT)
        frmOpeDiarioSectores.TxtDesModulo = vDes_Modulo
        vCod_Fabrica = Trim$(GridEX1.Value(GridEX1.Columns("Cod_Fabrica").Index))
        vAbr_Fabrica = DevuelveCampo("SELECT Abr_Fabrica FROM  TG_FABRICA WHERE Cod_Fabrica='" & vCod_Fabrica & "'", cCONNECT)
        vDes_Fabrica = DevuelveCampo("SELECT nom_Fabrica FROM  TG_FABRICA WHERE Cod_Fabrica='" & vCod_Fabrica & "'", cCONNECT)
        frmOpeDiarioSectores.txtAbr_Fabrica.Text = vAbr_Fabrica
        frmOpeDiarioSectores.txtNom_Fabrica.Text = vDes_Fabrica
        frmOpeDiarioSectores.TxtPrendas.Text = Trim$(GridEX1.Value(GridEX1.Columns("num_prendas").Index))
        frmOpeDiarioSectores.TxtOP.Text = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
        vcod = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
        vCod_OrdPro = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
        vDes_OrdPro = DevuelveCampo("SELECT b.Des_EstPro FROM   ES_OrdPro  a , ES_EstPRo b WHERE  a.Cod_EstPro = b.Cod_EstPRo AND a.Cod_Fabrica='" & vCod_Fabrica & "' AND a.Cod_OrdPro='" & vCod_OrdPro & "'", cCONNECT)
        frmOpeDiarioSectores.txtEstilo.Text = vDes_OrdPro
        vCodOperacion = Trim$(GridEX1.Value(GridEX1.Columns("operacion").Index))
        frmOpeDiarioSectores.TxtOperacion.Text = Trim$(GridEX1.Value(GridEX1.Columns("operacion").Index))
        vDesOperacion = DevuelveCampo("select Descripcion from Cf_Sectores_Operaciones_Generales WHERE cod_secconf='" & sCodSector & "' and operacion='" & vCodOperacion & "'", cCONNECT)
        frmOpeDiarioSectores.TxtDesOperacion = vDesOperacion
        frmOpeDiarioSectores.sfecha = dtpFecha.Value
        frmOpeDiarioSectores.TxtCodModulo.Enabled = False
        frmOpeDiarioSectores.TxtDesModulo.Enabled = False
        frmOpeDiarioSectores.txtAbr_Fabrica.Enabled = False
        frmOpeDiarioSectores.txtNom_Fabrica.Enabled = False
        frmOpeDiarioSectores.TxtOP.Enabled = False
        frmOpeDiarioSectores.txtEstilo.Enabled = False
        frmOpeDiarioSectores.TxtOperacion.Enabled = False
        frmOpeDiarioSectores.TxtDesOperacion.Enabled = False
        frmOpeDiarioSectores.cmdBuscaFabrica.Enabled = False
        frmOpeDiarioSectores.Caption = "Modificar Avance Diario Sector Operaciones"
        frmOpeDiarioSectores.Show 1
        BUSCAR
        fnuevo = GridEX1.Find(3, jgexEqual, vcod)
        Set frmOpeDiarioSectores = Nothing
    Case "ELIMINAR"
     ELIMINAR
        
    Case "LEERTICKETS"
        Frame1.Visible = True
        txtCod_modulo.SetFocus
        
    Case "VERDETALLE"
        If GridEX1.RowCount = 0 Then Exit Sub
        Dim frmIngSPS As New Frm_DetalleTickets
        frmIngSPS.SOP = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
        frmIngSPS.sCodSector = sCodSector
        frmIngSPS.smodulo = Trim$(GridEX1.Value(GridEX1.Columns("Cod_Modulo").Index))
        frmIngSPS.sfecha = Trim$(GridEX1.Value(GridEX1.Columns("fecha").Index))
        frmIngSPS.Show 1
        
  Case "SALIR"
     Unload Me
End Select
End Sub


Private Sub ELIMINAR()
Dim sCodOrdPro As String
Dim sCodFabrica As String
Dim sCod_Modulo As String

On Error GoTo errGrabar

If GridEX1.RowCount = 0 Then Exit Sub


 sCodOrdPro = Trim$(GridEX1.Value(GridEX1.Columns("op").Index))
 sCodFabrica = Trim$(GridEX1.Value(GridEX1.Columns("cod_fabrica").Index))
 sCod_Modulo = Trim$(GridEX1.Value(GridEX1.Columns("cod_modulo").Index))
  
  
  strSQL = "Cf_Up_Man_Avance_Diario_Operaciones_Sectores 'D','" & sCodSector & "','" & dtpFecha.Value & "','" & sCodFabrica & "','" & sCodOrdPro & "','" & sCod_Modulo & "'"
         
      If (MsgBox("Esta seguro que desea eliminar el Avance Diario Sector Operacion?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox ("Se elimino correctamente")
       Call BUSCAR
            
      End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "ACEPTAR"
        Call Guardar_tickets
        BUSCAR
        txtbarra.Text = ""
        txtbarra.SetFocus
    Case "CANCELAR"
        Frame1.Visible = False
End Select
End Sub

Sub Guardar_tickets()
    On Error GoTo Salvar_DatosErr
    
    strSQL = "EXEC cf_muestra_up_Avance_Diario_Operaciones_Sectores_tickets 'I','" & txtbarra.Text & "','" & vusu & "','','" & sCodSector & "','" & txtCod_modulo.Text & "','" & dtpFecha.Value & "',0,'" & ComputerName & "',0"

    ExecuteCommandSQL cCONNECT, strSQL
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub txtbarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Call Guardar_tickets
        BUSCAR
        txtbarra.Text = ""
        txtbarra.SetFocus
           'FunctButt3.SetFocus
    End If

End Sub

Private Sub txtCod_modulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
            Call BuscaModulo
    End If

End Sub

Public Sub BuscaModulo()
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    strSQL = " cf_muestra_modulos_produccion '" & sCodSector & "'"
    
    txtCod_modulo = ""
    txtNombre_modulo = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("Cod_Modulo").Index)
            Descripcion = .gexList.Value(.gexList.Columns("Descripcion").Index)
        End If
        
        If Codigo <> "" Then
            txtCod_modulo = RTrim(Codigo)
            txtNombre_modulo = RTrim(Descripcion)
        End If
        
            txtbarra.SetFocus
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

