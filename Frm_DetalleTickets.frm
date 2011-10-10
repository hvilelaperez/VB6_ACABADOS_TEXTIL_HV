VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form Frm_DetalleTickets 
   Caption         =   "Detalle Tickets"
   ClientHeight    =   4905
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9750
   LinkTopic       =   "Form1"
   ScaleHeight     =   4905
   ScaleWidth      =   9750
   StartUpPosition =   2  'CenterScreen
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   53
      TabIndex        =   0
      Top             =   0
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   7435
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "Frm_DetalleTickets.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "Frm_DetalleTickets.frx":0352
      Column(2)       =   "Frm_DetalleTickets.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "Frm_DetalleTickets.frx":04BE
      FormatStyle(2)  =   "Frm_DetalleTickets.frx":05F6
      FormatStyle(3)  =   "Frm_DetalleTickets.frx":06A6
      FormatStyle(4)  =   "Frm_DetalleTickets.frx":075A
      FormatStyle(5)  =   "Frm_DetalleTickets.frx":0832
      FormatStyle(6)  =   "Frm_DetalleTickets.frx":08EA
      FormatStyle(7)  =   "Frm_DetalleTickets.frx":09CA
      FormatStyle(8)  =   "Frm_DetalleTickets.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "Frm_DetalleTickets.frx":12CE
      PrinterProperties=   "Frm_DetalleTickets.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   7200
      TabIndex        =   1
      Top             =   4320
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"Frm_DetalleTickets.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "Frm_DetalleTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public SOP As String
Public sCodSector As String
Public sfecha As Date
Public smodulo As String


Sub MOSTRAR()

    Dim strSQL As String
    On Error GoTo Fin
        strSQL = "cf_muestra_up_Avance_Diario_Operaciones_Sectores_tickets 'V', '','" & vusu & "','" & SOP & "','" & sCodSector & "','" & smodulo & "','" & sfecha & "',0,'" & ComputerName & "',0"
    Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
    
    GridEX1.Columns("Cod_Ticket").Width = 1800
    GridEX1.Columns("Num_Prendas").Width = 1000
    GridEX1.Columns("Cod_Usuario").Width = 1500
    GridEX1.Columns("Pc").Width = 2000
    GridEX1.Columns("Fec_Registro").Width = 2500
    GridEX1.Columns("ID").Width = 0
    
    Exit Sub
Fin:
    MsgBox Err.Description, vbCritical + vbOKOnly, Me.Caption
End Sub

Private Sub Form_Load()
    MOSTRAR
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
    Case "ELIMINAR"
        Eliminar
        MOSTRAR
    Case "SALIR"
        Unload Me
    End Select
End Sub

Sub Eliminar()
    Dim Con As New ADODB.Connection
    Dim rs As New ADODB.Recordset
    On Error GoTo Salvar_DatosErr
    Dim strSQL As String
    
    
    Screen.MousePointer = vbHourglass

    Con.ConnectionString = cCONNECT
    Con.CommandTimeout = 10000
    Con.Open

        Con.BeginTrans

        
       strSQL = "cf_muestra_up_Avance_Diario_Operaciones_Sectores_tickets 'D', '','" & vusu & "','" & SOP & "','" & sCodSector & "','" & smodulo & "','" & sfecha & "',0,'" & ComputerName & "'," & Trim$(GridEX1.Value(GridEX1.Columns("ID").Index)) & ""



        ExecuteCommandSQL cCONNECT, strSQL

        Con.CommitTrans


        Screen.MousePointer = vbDefault
        MsgBox "Los datos fueron eliminados con éxito.", vbInformation, "Mensaje"
        
        Set rs = Nothing

    Exit Sub
Salvar_DatosErr:
    Con.RollbackTrans
    Set Con = Nothing
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Eliminar"
End Sub

