VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form FrmMant_TipoAdd_Modif 
   Caption         =   "Mantenimiento"
   ClientHeight    =   2085
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6075
   LinkTopic       =   "Form1"
   ScaleHeight     =   2085
   ScaleWidth      =   6075
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtDes_Proceso 
      Height          =   285
      Left            =   2280
      TabIndex        =   3
      Top             =   840
      Width           =   3495
   End
   Begin VB.TextBox TxtTip_Proceso 
      Height          =   285
      Left            =   1440
      TabIndex        =   2
      Top             =   840
      Width           =   855
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   1800
      TabIndex        =   4
      Top             =   1440
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"FrmMant_TipoAdd_Modif.frx":0000
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin VB.TextBox TxtDes_Trabajador 
      Height          =   285
      Left            =   2280
      TabIndex        =   1
      Top             =   480
      Width           =   3495
   End
   Begin VB.TextBox TxtCod_Trabajador 
      Height          =   285
      Left            =   1440
      TabIndex        =   0
      Top             =   480
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Tipo de Proceso "
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Trabajador"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   480
      Width           =   855
   End
End
Attribute VB_Name = "FrmMant_TipoAdd_Modif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vCod_Fabrica As String
Public vTip_Trabajador As String
Public vOpcion As String
Public Codigo, Descripcion   As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ACEPTAR"
            Aceptar
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Private Sub Aceptar()
On Error GoTo Err_Aceptar
Dim strSQL As String
    strSQL = "AC_MANT_Trabajador_Tipo_Proceso '" & vOpcion & "','" & vCod_Fabrica & "','" & vTip_Trabajador & "','" & TxtCod_Trabajador & "','" & TxtTip_Proceso & "'"
        
    ExecuteCommandSQL cCONNECT, strSQL
    Unload Me
    Exit Sub
Err_Aceptar:
    ErrorHandler Err, "Aceptar"
End Sub

Private Sub Busca_Trabajador(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Cod_Trabajador, Apellido_Paterno + ' ' +  Apellido_Materno + ', ' + Nombre_Trabajador AS Trabajador FROM tg_operario where Cod_trabajador like '%" & TxtCod_Trabajador & "%' and cod_fabrica = '" & vCod_Fabrica & "' and tip_trabajador = '" & vTip_Trabajador & "'"
        Case 2: strSQL = "SELECT Cod_Trabajador, Apellido_Paterno + ' ' +  Apellido_Materno + ', ' + Nombre_Trabajador AS Trabajador FROM tg_operario where Apellido_Paterno + ' ' +  Apellido_Materno + ', ' + Nombre_Trabajador like '%" & TxtDes_Trabajador & "%' and cod_fabrica = '" & vCod_Fabrica & "' and tip_trabajador = '" & vTip_Trabajador & "'"
    End Select
    
    TxtCod_Trabajador = "": TxtDes_Trabajador = ""
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Trabajador"
        .CARGAR_DATOS
        Codigo = "": Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("Cod_Trabajador").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Trabajador").Index)
        End If
        
        If Codigo <> "" Then
            TxtCod_Trabajador = RTrim(Codigo)
            TxtDes_Trabajador = RTrim(Descripcion)
        End If
    End With
    TxtTip_Proceso.SetFocus
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Private Sub TxtCod_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Trabajador 1
End Sub



Private Sub TxtDes_Proceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Tipo_Proceso_Inspeccion 2
End Sub

Private Sub TxtDes_Trabajador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Trabajador 2
End Sub


Private Sub Busca_Tipo_Proceso_Inspeccion(Opcion As Integer)
    Dim sField As String, iRows As Long
    Dim rstAux As ADODB.Recordset

    Select Case Opcion
        Case 1: strSQL = "SELECT Tipo_Proceso,Des_Tipo_Proceso FROM AC_Tipo_Proceso_Inspeccion where Tipo_Proceso like '%" & TxtTip_Proceso & "%'"
        Case 2: strSQL = "SELECT Tipo_Proceso,Des_Tipo_Proceso FROM AC_Tipo_Proceso_Inspeccion where Des_Tipo_Proceso like '%" & TxtDes_Proceso & "%'"
    End Select
    
    TxtTip_Proceso = "": TxtDes_Proceso = ""
    With frmBusqGeneral1
        Set .oParent = Me
        .sQuery = strSQL
        .Caption = "Seleccionar Tipo de Proceso"
        .CARGAR_DATOS
        Codigo = "": Descripcion = ""
        
        iRows = .DGridLista.RowCount
        Set rstAux = .DGridLista.ADORecordset
        If .DGridLista.RowCount > 1 Then
            .Show vbModal
        ElseIf .DGridLista.RowCount = 1 Then
            Codigo = .DGridLista.Value(.DGridLista.Columns("Tipo_Proceso").Index)
            Descripcion = .DGridLista.Value(.DGridLista.Columns("Des_Tipo_Proceso").Index)
        End If
        
        If Codigo <> "" Then
            TxtTip_Proceso = RTrim(Codigo)
            TxtDes_Proceso = RTrim(Descripcion)
        End If
    End With
    FunctButt1.SetFocus
    Unload frmBusqGeneral1
    Set frmBusqGeneral1 = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub


Private Sub TxtTip_Proceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Busca_Tipo_Proceso_Inspeccion 1
End Sub
