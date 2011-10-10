VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmMante_TipoInspe 
   Caption         =   "Mantenimiento de Tipo de Inspección"
   ClientHeight    =   6270
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   ScaleHeight     =   6270
   ScaleWidth      =   7920
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   2640
      Left            =   6720
      TabIndex        =   9
      Top             =   1800
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   4657
      Custom          =   $"FrmMante_TipoInspe.frx":0000
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1100
      ControlHeigth   =   800
      ControlSeparator=   110
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   735
      Left            =   6720
      TabIndex        =   2
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox TxtDes_TipTrabajador 
      Height          =   285
      Left            =   2400
      TabIndex        =   8
      Top             =   1080
      Width           =   4095
   End
   Begin VB.TextBox TxtDes_Fabrica 
      Height          =   285
      Left            =   2400
      TabIndex        =   7
      Top             =   720
      Width           =   4095
   End
   Begin VB.TextBox TxtCod_Fabrica 
      Height          =   285
      Left            =   1800
      TabIndex        =   0
      Top             =   720
      Width           =   615
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4575
      Left            =   0
      TabIndex        =   3
      Top             =   1560
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   8070
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmMante_TipoInspe.frx":00E1
      Column(2)       =   "FrmMante_TipoInspe.frx":01A9
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmMante_TipoInspe.frx":024D
      FormatStyle(2)  =   "FrmMante_TipoInspe.frx":0385
      FormatStyle(3)  =   "FrmMante_TipoInspe.frx":0435
      FormatStyle(4)  =   "FrmMante_TipoInspe.frx":04E9
      FormatStyle(5)  =   "FrmMante_TipoInspe.frx":05C1
      FormatStyle(6)  =   "FrmMante_TipoInspe.frx":0679
      ImageCount      =   0
      PrinterProperties=   "FrmMante_TipoInspe.frx":0759
   End
   Begin VB.TextBox TxtTip_Trabajador 
      Height          =   285
      Left            =   1800
      TabIndex        =   1
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Mantenimiento de Tipo de Inspección"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1320
      TabIndex        =   6
      Top             =   120
      Width           =   5295
   End
   Begin VB.Label Label4 
      Caption         =   "Fabrica :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label7 
      Caption         =   "Tipo Trabajador :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   1575
   End
End
Attribute VB_Name = "FrmMante_TipoInspe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Codigo, Descripcion As String


Private Sub CARGAR()
    Dim strSQL As String
    strSQL = "AC_MANT_Trabajador_Tipo_Proceso 'M','" & TxtCod_Fabrica & "','" & TxtTip_Trabajador & "'"
    
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    

End Sub

Private Sub CmdBuscar_Click()
    CARGAR
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            Load FrmMant_TipoAdd_Modif
                FrmMant_TipoAdd_Modif.TxtCod_Trabajador.Enabled = True
                FrmMant_TipoAdd_Modif.TxtDes_Trabajador.Enabled = True
                FrmMant_TipoAdd_Modif.TxtCod_Trabajador.Text = ""
                FrmMant_TipoAdd_Modif.TxtDes_Trabajador.Text = ""
                FrmMant_TipoAdd_Modif.TxtTip_Proceso.Text = ""
                FrmMant_TipoAdd_Modif.TxtDes_Proceso.Text = ""
                FrmMant_TipoAdd_Modif.vCod_Fabrica = Trim(TxtCod_Fabrica)
                FrmMant_TipoAdd_Modif.vTip_Trabajador = Trim(TxtTip_Trabajador)
                FrmMant_TipoAdd_Modif.vOpcion = "I"
                FrmMant_TipoAdd_Modif.Show 1
                CARGAR
            Set FrmMant_TipoAdd_Modif = Nothing
            
        Case "MODIFICAR"
            Load FrmMant_TipoAdd_Modif
                FrmMant_TipoAdd_Modif.TxtCod_Trabajador.Text = GridEX1.Value(GridEX1.Columns("Cod_Trabajador").Index)
                FrmMant_TipoAdd_Modif.TxtDes_Trabajador.Text = GridEX1.Value(GridEX1.Columns("Trabajador").Index)
                FrmMant_TipoAdd_Modif.TxtTip_Proceso.Text = GridEX1.Value(GridEX1.Columns("Tipo_Proceso").Index)
                FrmMant_TipoAdd_Modif.TxtDes_Proceso.Text = GridEX1.Value(GridEX1.Columns("Des_Tipo_Proceso").Index)
                FrmMant_TipoAdd_Modif.vCod_Fabrica = Trim(TxtCod_Fabrica)
                FrmMant_TipoAdd_Modif.vTip_Trabajador = Trim(TxtTip_Trabajador)
                FrmMant_TipoAdd_Modif.TxtCod_Trabajador.Enabled = False
                FrmMant_TipoAdd_Modif.TxtDes_Trabajador.Enabled = False
                FrmMant_TipoAdd_Modif.vOpcion = "U"
                FrmMant_TipoAdd_Modif.Show 1
                
                Dim ireg As Integer
                ireg = GridEX1.Row
                CARGAR
                GridEX1.Row = ireg
            Set FrmMant_TipoAdd_Modif = Nothing
        Case "SALIR"
            Unload Me
    End Select
End Sub


Private Sub Busca_Fabrica(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT cod_fabrica,nom_fabrica FROM Tg_Empresa where cod_fabrica like '%" & TxtCod_Fabrica & "%'"
        Case 2: strSQL = "SELECT cod_fabrica,nom_fabrica FROM Tg_Empresa where nom_fabrica like '%" & TxtDes_Fabrica & "%'"
    End Select
    
    TxtCod_Fabrica = "": TxtDes_Fabrica = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Fabrica"
        .CARGAR_DATOS
        Codigo = "": Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("cod_fabrica").Index)
            Descripcion = .gexList.Value(.gexList.Columns("nom_fabrica").Index)
        End If
        
        If Codigo <> "" Then
            TxtCod_Fabrica = RTrim(Codigo)
            TxtDes_Fabrica = RTrim(Descripcion)
        End If
    End With
   TxtTip_Trabajador.SetFocus
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub TxtCod_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Fabrica 1
End Sub

Private Sub TxtDes_Fabrica_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Fabrica 2
End Sub

Private Sub TxtDes_TipTrabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Tipo_Trab 2
End Sub

Private Sub Busca_Tipo_Trab(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "select tip_planilla,descripcion FROM Rh_Tipo_Planilla where cod_fabrica ='" & TxtCod_Fabrica & "' and tip_planilla like '%" & TxtTip_Trabajador & "%'"
        Case 2: strSQL = "select tip_planilla,descripcion FROM Rh_Tipo_Planilla where cod_fabrica ='" & TxtCod_Fabrica & "' and descripcion like '%" & TxtDes_TipTrabajador & "%'"
    End Select
    
    TxtTip_Trabajador = "": TxtDes_TipTrabajador = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Tipo de Trabajador"
        .CARGAR_DATOS
        Codigo = "": Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("tip_planilla").Index)
            Descripcion = .gexList.Value(.gexList.Columns("descripcion").Index)
        End If
        
        If Codigo <> "" Then
            TxtTip_Trabajador = RTrim(Codigo)
            TxtDes_TipTrabajador = RTrim(Descripcion)
        End If
    End With
    CmdBuscar.SetFocus
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub TxtTip_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Tipo_Trab 1
End Sub
