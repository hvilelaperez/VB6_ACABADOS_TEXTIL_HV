VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCajaPreDespacho 
   Caption         =   "Cajas Pre Despacho"
   ClientHeight    =   9180
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8880
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9180
   ScaleWidth      =   8880
   StartUpPosition =   2  'CenterScreen
   Begin FunctionsButtons.FunctButt FunctButt4 
      Height          =   720
      Left            =   120
      TabIndex        =   27
      Top             =   8520
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   1058
      Custom          =   "0~0~GENERARBARRA~Verdadero~Verdadero~&Generar Caja Realizada Barra~0~0~1~~0~Falso~Falso~&Generar Caja Realizada Barra~"
      Orientacion     =   1
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   600
      ControlSeparator=   40
   End
   Begin VB.Frame FraBarra 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   2760
      TabIndex        =   20
      Top             =   3960
      Visible         =   0   'False
      Width           =   3375
      Begin VB.CommandButton CmdSalir 
         Cancel          =   -1  'True
         Caption         =   "Salir"
         Height          =   615
         Left            =   1800
         TabIndex        =   26
         Top             =   1560
         Width           =   1095
      End
      Begin VB.CommandButton CmdRealiTer 
         Default         =   -1  'True
         Height          =   615
         Left            =   360
         TabIndex        =   25
         Top             =   1560
         Width           =   1095
      End
      Begin MSComCtl2.DTPicker DtpFechaBarra 
         Height          =   255
         Left            =   1320
         TabIndex        =   23
         Top             =   480
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         Format          =   19136513
         CurrentDate     =   40841
      End
      Begin VB.TextBox TxtCodBarra 
         Height          =   285
         Left            =   1320
         TabIndex        =   24
         Top             =   960
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Código :"
         Height          =   255
         Left            =   480
         TabIndex        =   22
         Top             =   960
         Width           =   495
      End
      Begin VB.Label LblFechaBarra 
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   480
         TabIndex        =   21
         Top             =   480
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Seleccionar Opción a Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   16
      Top             =   0
      Width           =   8655
      Begin VB.TextBox txtId_Caja 
         Height          =   285
         Left            =   6240
         TabIndex        =   29
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton optCaja 
         Caption         =   "Cajas por Terminar"
         Height          =   255
         Left            =   4320
         TabIndex        =   28
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton OptCajaTerminar 
         Caption         =   "Cajas por Terminar"
         Height          =   255
         Left            =   2640
         TabIndex        =   19
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton OptCajaRealizar 
         Caption         =   "Cajas por Realizar"
         Height          =   255
         Left            =   960
         TabIndex        =   18
         Top             =   360
         Width           =   1695
      End
      Begin VB.OptionButton OptTodo 
         Caption         =   "Todo"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frafecha 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   3000
      TabIndex        =   12
      Top             =   3840
      Visible         =   0   'False
      Width           =   2895
      Begin FunctionsButtons.FunctButt FunctButt3 
         Height          =   510
         Left            =   240
         TabIndex        =   15
         Top             =   1080
         Width           =   2460
         _ExtentX        =   4339
         _ExtentY        =   900
         Custom          =   $"frmCajaPreDespacho.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1155
         ControlHeigth   =   490
         ControlSeparator=   110
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   315
         Left            =   840
         TabIndex        =   13
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   19136513
         CurrentDate     =   40812
      End
      Begin VB.Label Label4 
         Caption         =   "Fecha :"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   2415
      Left            =   1440
      TabIndex        =   3
      Top             =   3840
      Visible         =   0   'False
      Width           =   5535
      Begin VB.TextBox txtObservacion 
         Height          =   1035
         Left            =   1080
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   600
         Width           =   4335
      End
      Begin VB.TextBox txtCodModulo 
         Height          =   320
         Left            =   1080
         TabIndex        =   5
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtDesModulo 
         Height          =   320
         Left            =   1800
         TabIndex        =   6
         Top             =   240
         Width           =   3615
      End
      Begin FunctionsButtons.FunctButt FunctButt2 
         Height          =   525
         Left            =   1800
         TabIndex        =   8
         Top             =   1750
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   926
         Custom          =   $"frmCajaPreDespacho.frx":0096
         Orientacion     =   0
         Style           =   1
         Language        =   0
         TypeImageList   =   0
         ControlWidth    =   1100
         ControlHeigth   =   500
         ControlSeparator=   40
      End
      Begin VB.Label Label1 
         Caption         =   "Observación"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "Módulo"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   345
         Width           =   615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Buscar"
      Height          =   375
      Left            =   7200
      TabIndex        =   1
      Top             =   960
      Width           =   1575
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Left            =   840
      TabIndex        =   0
      Top             =   960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Format          =   19136513
      CurrentDate     =   40812
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   7065
      Left            =   120
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1440
      Width           =   6945
      _ExtentX        =   12250
      _ExtentY        =   12462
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
      Column(1)       =   "frmCajaPreDespacho.frx":0131
      Column(2)       =   "frmCajaPreDespacho.frx":01F9
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmCajaPreDespacho.frx":029D
      FormatStyle(2)  =   "frmCajaPreDespacho.frx":03D5
      FormatStyle(3)  =   "frmCajaPreDespacho.frx":0485
      FormatStyle(4)  =   "frmCajaPreDespacho.frx":0539
      FormatStyle(5)  =   "frmCajaPreDespacho.frx":0611
      FormatStyle(6)  =   "frmCajaPreDespacho.frx":06C9
      FormatStyle(7)  =   "frmCajaPreDespacho.frx":07A9
      FormatStyle(8)  =   "frmCajaPreDespacho.frx":0855
      ImageCount      =   0
      PrinterProperties=   "frmCajaPreDespacho.frx":0905
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   7665
      Left            =   7125
      TabIndex        =   2
      Top             =   1440
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   13520
      Custom          =   $"frmCajaPreDespacho.frx":0ADD
      Orientacion     =   1
      Style           =   1
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1600
      ControlHeigth   =   600
      ControlSeparator=   40
   End
   Begin VB.Label Label3 
      Caption         =   "Fecha"
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   960
      Width           =   615
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   7800
      Top             =   240
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmCajaPreDespacho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public strSQL As String
Public sTipo As String
Public codigo As String
Public descripcion As String
Dim PROC As String
Dim mensaje  As Variant
Dim sTotalCaja As Long
Dim srestar As Integer
Dim sCliente1 As String
Dim sfecha As Date
Dim ilin As Integer
Dim RS As New ADODB.Recordset
Dim lId As Long



Private Sub CmdRealiTer_Click()
    Dim mensaje As String
    Dim fec As String
    Dim strSQL As String
    
    On Error GoTo errGrabar
    
    fec = Trim$(Trim$(DtpFechaBarra.Value))
    mensaje = ""
   If PROC = "REALIZARBARRA" Then
        'mensaje = " Realizar Caja Barra?"
        Call Realizar(1, Trim(txtCodBarra.Text), fec, mensaje)
    ElseIf PROC = "TERMINARBARRA" Then
        'mensaje = " Terminar Caja Barra?"
        Call Terminar(1, Trim(txtCodBarra.Text), fec, mensaje)
    ElseIf PROC = "REVERTIRREABARRA" Then
        'mensaje = " Revertir Realización de Caja Barra?"
        Call Realizar(2, Trim(txtCodBarra.Text), fec, mensaje)
    ElseIf PROC = "REVERTIRTERBARRA" Then
        'mensaje = " Revertir Terminación de Caja Barra?"
        Call Terminar(2, Trim(txtCodBarra.Text), fec, mensaje)
    ElseIf PROC = "GENERARBARRA" Then
        strSQL = "CF_MAN_CAJA_PRE_DESPACHO_GENERA_CAJA_DIRECTAMENTE_REALIZADA '" & Trim(txtCodBarra.Text) & "','" & fec & "'"
        Call ExecuteCommandSQL(cCONNECT, strSQL)
         MsgBox ("Se Generó Correctamente"), vbInformation
    End If
        'FraBarra.Visible = False
        txtCodBarra.Text = ""
        txtCodBarra.SetFocus
        i = GridEX1.Row
        Buscar
        GridEX1.Row = i

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Generar"
End Sub

Private Sub CmdSalir_Click()
    FraBarra.Visible = False
End Sub

Private Sub Command1_Click()
    Buscar
End Sub

Public Sub Buscar()
On Error GoTo Err_Buscar
If OptTodo.Value = True Then
    strSQL = "EXEC CF_SEL_CAJA_PRE_DESPACHO '" & DTPicker1.Value & "','1,'''"
ElseIf OptCajaRealizar.Value = True Then
    strSQL = "EXEC CF_SEL_CAJA_PRE_DESPACHO '" & DTPicker1.Value & "','2','P'"
ElseIf OptCajaTerminar.Value = True Then
    strSQL = "EXEC CF_SEL_CAJA_PRE_DESPACHO '" & DTPicker1.Value & "','3','R'"
ElseIf optCaja.Value = True Then
    strSQL = "EXEC CF_SEL_CAJA_PRE_DESPACHO '" & DTPicker1.Value & "','4','R','" & txtId_Caja.Text & "'"
End If

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)
'GridEX1.Columns("Descripcion").Width = 4000
'GridEX1.Columns("Tiempo_Estandar").Width = 2800
'GridEX1.FrozenColumns = 3

GridEX1.Columns("ID").Width = 600

GridEX1.Columns("COD_MODULO").Caption = "CODIGO"
GridEX1.Columns("COD_MODULO").Width = 700

GridEX1.Columns("DES_MODULO").Caption = "MODULO"
GridEX1.Columns("DES_MODULO").Width = 1000

GridEX1.Columns("FLG_STATUS").Caption = "ESTADO"
GridEX1.Columns("FLG_STATUS").Width = 700


GridEX1.Columns("OBSERVACION").Width = 1000

GridEX1.Columns("FEC_CREACION").Caption = "FEC. CREACION"
GridEX1.Columns("FEC_CREACION").Width = 1100

GridEX1.Columns("FEC_REALIZACION").Caption = "FEC. REALIZACION"
GridEX1.Columns("FEC_REALIZACION").Width = 1100

GridEX1.Columns("FEC_TERMINO").Caption = "FEC. TERMINO"
GridEX1.Columns("FEC_TERMINO").Width = 1100


Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Caja Pre Despacho"
End Sub



Private Sub DtpFechaBarra_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        txtCodBarra.SetFocus
    End If
End Sub

Private Sub DTPicker1_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        Command1.SetFocus
    End If
End Sub

Private Sub DTPicker2_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = "13" Then
        FunctButt3.SetFocus
    End If
End Sub

Private Sub Form_Load()
    Dim sSeguridad  As String
    sSeguridad = get_botones1(Me, vper, vemp, Me.Name)
    
    
    
    Me.FunctButt1.FunctionsUser = sSeguridad
    Me.FunctButt4.FunctionsUser = sSeguridad
    
    DTPicker1.Value = Date
    'OptTodo.Value = True
    optCaja.Value = True
    Buscar
    
    
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim M As Printer
    Select Case ActionName
     
      Case "ADICIONAR"
            Frame1.Visible = True
            Frame1.Caption = "Adicionar"
            txtCodModulo.SetFocus
            sTipo = "I"
          
      Case "MODIFICAR"
            If GridEX1.RowCount = 0 Then
                MsgBox "No hay registros para modificar", vbExclamation
                Exit Sub
            End If
            Frame1.Visible = True
            Frame1.Caption = "Modificar"
            txtCodModulo = Trim$(GridEX1.Value(GridEX1.Columns("cod_modulo").Index))
            txtDesModulo = Trim$(GridEX1.Value(GridEX1.Columns("des_modulo").Index))
            txtObservacion = Trim$(GridEX1.Value(GridEX1.Columns("observacion").Index))
            sTipo = "U"
    '        Load frmCajaPreDespacho2
    '        frmCajaPreDespacho2.sAccion = "U"
    '        frmCajaPreDespacho2.sID = Trim$(GridEX1.Value(GridEX1.Columns("id").Index))
    '        frmCajaPreDespacho2.sCodModulo = Trim$(GridEX1.Value(GridEX1.Columns("cod_modulo").Index))
    '        frmCajaPreDespacho2.sObservacion = Trim$(GridEX1.Value(GridEX1.Columns("observacion").Index))
    '        frmCajaPreDespacho2.Caption = "Modificar"
    '        frmCajaPreDespacho2.Show 1
    '        Buscar
    '        Set frmMantEstCliTemOpeSector = Nothing
           
      Case "ELIMINAR"
            Call ELIMINAR
            i = GridEX1.Row
            Buscar
            GridEX1.Row = i
      
      Case "DETALLE"
            If Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) = "" Then
                MsgBox "Debe seleccionar un registro", vbExclamation
                Exit Sub
            End If
            'Load frmCajaPreDespacho2
            frmCajaPreDespacho2.sID = Trim$(GridEX1.Value(GridEX1.Columns("id").Index))
            frmCajaPreDespacho2.Caption = "Detalle para " & Trim$(GridEX1.Value(GridEX1.Columns("id").Index))
            frmCajaPreDespacho2.Show 1
            Set frmMantEstCliTemOpeSector = Nothing
            i = GridEX1.Row
            Buscar
            GridEX1.Row = i
            
      Case "REALIZAR"
            PROC = "REALIZAR"
            
            If GridEX1.RowCount = 0 Then MsgBox "No hay registros", vbExclamation: Exit Sub
            
            If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) = "R" Then
                Frafecha.Visible = False
                Call FunctButt3_ActionClick(0, 0, "ACEPTAR")
            Else
                Frafecha.Visible = True
                Frafecha.Caption = "REALIZACION"
                DTPicker2.SetFocus
                DTPicker2.Value = DTPicker1.Value
            End If
                                 
      Case "TERMINAR"
            PROC = "TERMINAR"
            
            If GridEX1.RowCount = 0 Then MsgBox "No hay registros", vbExclamation: Exit Sub
            
            If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) = "T" Then
                Frafecha.Visible = False
                Call FunctButt3_ActionClick(0, 0, "ACEPTAR")
            Else
                Frafecha.Visible = True
                Frafecha.Caption = "TERMINACION"
                DTPicker2.SetFocus
                DTPicker2.Value = DTPicker1.Value
            End If
            
      Case "REALIZARBARRA"

            PROC = ActionName
            Call Mostrar(True, "Realizar Caja Barra")
            
      Case "TERMINARBARRA"

            PROC = ActionName
            Call Mostrar(True, "Terminar Caja Barra")
            
      Case "REVERTIRREABARRA"
            PROC = ActionName
            Call Mostrar(False, "Revertir realización Caja Barra")
            
      Case "REVERTIRTERBARRA"
            PROC = ActionName
            Call Mostrar(False, "Revertir Terminación Caja Barra")
            
      Case "IMPRIMIR"
              If GridEX1.RowCount = 0 Then Exit Sub
                mensaje = MsgBox("¿Está seguro de imprimir Etiqueta?", vbYesNo)
                If mensaje = vbNo Then Exit Sub
                    For Each M In Printers
                        If UCase(M.DeviceName) = "ZEBRA" Then
                        ' Set printer as system default.
                        Set Printer = M
                        ' Stop looking for a printer.
                    Exit For
                        End If
                    Next
                Call Impresion
      Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub Mostrar(flag As Boolean, NOM As String)
    FraBarra.Visible = True
    LblFechaBarra.Visible = flag
    DtpFechaBarra.Visible = flag
    If DtpFechaBarra.Visible = True Then
        DtpFechaBarra.Value = DTPicker1.Value
        'DtpFechaBarra.SetFocus
    Else
        'TxtCodBarra.SetFocus
    End If
    CmdRealiTer.Caption = NOM
    FraBarra.Caption = NOM
    txtCodBarra.Text = ""
    txtCodBarra.SetFocus
End Sub

Sub Impresion()
On Error GoTo Err_Buscar
    'sTotalCaja = DevuelveCampo("select isnull(sum(num_prendas - Num_Prendas_Saldo_Despachadas ),0) from  SL_detallecaja where num_caja=" & GridEX1.Value(GridEX1.Columns("Num_Caja").Index), cCONNECT)
    'sCliente1 = DevuelveCampo("select nom_cliente from tg_cliente where abr_cliente= '" & GridEX1.Value(GridEX1.Columns("abr_cliente").Index) & "'", cCONNECT)
    sfecha = Date
    Call Etiqueta(GridEX1.Value(GridEX1.Columns("id").Index))
    strSQL = "CF_Actualiza_Fecha_Impresion_Caja_pre_despacho " & CLng(GridEX1.Value(GridEX1.Columns("ID").Index))
    ExecuteSQL cCONNECT, strSQL
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Impresión"
End Sub


Sub Etiqueta(ByVal Num_Caja As Long)
Dim i As Long
Dim iCamposFijos, iCampo, iCol, iFil As Integer
Dim Campo As Object

On Error GoTo errImpresion
Set RS = Nothing
RS.CursorLocation = adUseClient
RS.Open "CF_INFORMACION_DETALLE_CAJA_PRE_DESPACHO  " & Num_Caja, cCONNECT
'sTotalCaja = rs!TOT_PRENDAS
'sCliente1 = rs!NOM_CLIENTE

sTotalCaja = RS!TOTAL
sCliente1 = RS!CLIENTE

i = 495
If RS.RecordCount Then
    Printer.Print "   "
    Printer.Print "   ^FX Precompiled file for C:\Workarea\images\Logo.bmp width (pixels)=148 height (pixels)=91^FS"
    Printer.Print "   ^FX Scale factors: xf=1.000 yf=1.000 orientation=270 scaled width (bytes)=12 scaled height (bytes)=148^FS"
    Printer.Print "   ~DG_ZWIDLog,1776,12,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   N02B6DB5AD6B58,"
    Printer.Print "   N02P08,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   N014836B5ABH5,"
    Printer.Print "   P08,"
    Printer.Print "   P086,"
    Printer.Print "   P08,"
    Printer.Print "   N036016HADI58,"
    Printer.Print "   N02,"
    Printer.Print "   N02O018,"
    Printer.Print "   N02,"
    Printer.Print "   N02O018,"
    Printer.Print "   N02,"
    Printer.Print "   N02O018,"
    Printer.Print "   N02,"
    Printer.Print "   N02DAD6B5IAB,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   O0A8IA012,"
    Printer.Print "   N0202I0821,"
    Printer.Print "   N02K0821,"
    Printer.Print "   N02K0841,"
    Printer.Print "   N02K0861,"
    Printer.Print "   N02K0801,"
    Printer.Print "   N02L061,"
    Printer.Print "   N02K0801,"
    Printer.Print "   N02K0861,"
    Printer.Print "   N02BI51015,"
    Printer.Print "   S04,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   O080404,"
    Printer.Print "   N0H3D9D58,"
    Printer.Print "   N02,"
    Printer.Print "   N02K0C,"
    Printer.Print "   N02814,"
    Printer.Print "   O02H1808,"
    Printer.Print "   P01I08,"
    Printer.Print "   O03H1808,"
    Printer.Print "   P01I08,"
    Printer.Print "   O0301808,"
    Printer.Print "   N02818H08,"
    Printer.Print "   N02H02H08,"
    Printer.Print "   L0102K04,"
    Printer.Print "   L04H2410828,"
    Printer.Print "   K0H1015A52A,"
    Printer.Print "   M024,"
    Printer.Print "   J0H148,"
    Printer.Print "   K04012D4902,"
    Printer.Print "   J0108421326A8,"
    Printer.Print "   J0H4202K08,"
    Printer.Print "   J0H102AK04,"
    Printer.Print "   I0140482H0401,"
    Printer.Print "   I0H12H02015HD4,"
    Printer.Print "   I0C4049201I012,"
    Printer.Print "   I0109H0201I08,"
    Printer.Print "   H01H4H092015241248,"
    Printer.Print "   H0150920201I08,"
    Printer.Print "   02H04H0520H1241249,"
    Printer.Print "   H02A09202018H08I02,"
    Printer.Print "   H0102H0H2H0124124904,"
    Printer.Print "   H0410H10A238H08I0208,"
    Printer.Print "   08542I41481241249041,"
    Printer.Print "   N08K08I02104,"
    Printer.Print "   H0929H240HEB5A1249H02,"
    Printer.Print "   1K080AH0841CI04904,"
    Printer.Print "   H09048082L0924H02,"
    Printer.Print "   I040J2K0AI08908,"
    Printer.Print "   212120809583508124204,"
    Printer.Print "   K040814H01854010208,"
    Printer.Print "   024920H2H0875I020102,"
    Printer.Print "   4J048048J0C28AH48,"
    Printer.Print "   0684201402J0102J08,"
    Printer.Print "   H020H841208I08102492,"
    Printer.Print "   040402I04J0AH48,"
    Printer.Print "   0320904A408I08I0892,"
    Printer.Print "   I0402H012J0525H2,"
    Printer.Print "   032090248P092,"
    Printer.Print "   K048012J5C9H24,"
    Printer.Print "   014A4H0H8012H4I080A4,"
    Printer.Print "   J01242L024812,"
    Printer.Print "   H049H0101HDB768024028,"
    Printer.Print "   01H0H2H0AK0A4H028,"
    Printer.Print "   I090I82K0812482,"
    Printer.Print "   H0A02H0H2K05I01,"
    Printer.Print "   I09H048AL0492H4,"
    Printer.Print "   K04H02K0C,"
    Printer.Print "   H04851252K02JA8,"
    Printer.Print "   I02J02K08,"
    Printer.Print "   N02K08,"
    Printer.Print "   N02161508,"
    Printer.Print "   N02J108,"
    Printer.Print "   N021J08,"
    Printer.Print "   N02I1908,"
    Printer.Print "   N02E160A8,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   N02506DA8,"
    Printer.Print "   N02H1I08,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   N0201I08,"
    Printer.Print "   N0231I08,"
    Printer.Print "   N02010908,"
    Printer.Print "   N02H10908,"
    Printer.Print "   N0216H108,"
    Printer.Print "   N02H01908,"
    Printer.Print "   N02I0108,"
    Printer.Print "   N02H01808,"
    Printer.Print "   N02I02H8,"
    Printer.Print "   N02H01I8,"
    Printer.Print "   O0IA02,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   O0IAD5,"
    Printer.Print "   N02K08,"
    Printer.Print "   N02K04,"
    Printer.Print "   N02K08,"
    Printer.Print "   N0160B,"
    Printer.Print "   O0I180C,"
    Printer.Print "   O0H1I08,"
    Printer.Print "   P0H18,"
    Printer.Print "   O03H080C,"
    Printer.Print "   O0I1,"
    Printer.Print "   N03605H08,"
    Printer.Print "   T0C,"
    Printer.Print "   N02,"
    Printer.Print "   T08,"
    Printer.Print "   N017DEF78,"
    Printer.Print "   ,"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   :"
    Printer.Print "   ^XA"
    Printer.Print "   ^PRC "
    Printer.Print "   ^LH0,0^FS"
    Printer.Print "   ^LL1261"
    Printer.Print "   ^MD0"
    Printer.Print "   ^MNY"
    Printer.Print "   ^LH0,0^FS"
    'aqui
    
    Printer.Print "   ^FO740,235^A0R,39,32^CI13^FR^FDCliente : " & sCliente1 & "^FS"
    Printer.Print "   ^FO740,700^A0R,39,32^CI13^FR^FD" & sfecha & "^FS"
    
    
    Printer.Print "   ^BY3,3.0^FO649,873^BCR,120,N,Y,N^FR^FD>:" & Right("0000000" & Num_Caja, 7) & "^FS"
    Printer.Print "   ^FO660,343^A0R,68,54^CI13^FR^FDCAJA  #  : " & Right("0000000" & Num_Caja, 7) & "^FS"
    
'    Printer.Print "   ^FO672,343^A0R,68,54^CI13^FR^FDCAJA  #  : " & Right("0000000" & Num_Caja, 7) & "^FS"
    'TITULOS
    Printer.Print "   ^FO581,75^A0R,39,32^CI13^FR^FDNP^FS"
    Printer.Print "   ^FO581, 201^A0R,39,32^CI13^FR^FDEst. Cliente^FS"
    Printer.Print "   ^FO581,425^A0R,39,32^CI13^FR^FDColor^FS"
    Printer.Print "   ^FO581,594^A0R,39,32^CI13^FR^FDCal.^FS"
    'CABECERAS
    iCol = 732
    iCamposFijos = 6
    'For iCampo = iCamposFijos To rs.Fields.Count - 1
    For iCampo = iCamposFijos To RS.Fields.Count - 3
        Set Campo = RS(iCampo)
        Printer.Print "   ^FO586," & iCol & "^A0R,36,28^CI13^FR^FD" & Campo.Name & "^FS"
        iCol = iCol + 99
        'rs.MoveNext
    Next
    iCol = 732
    iFil = 495
    iCamposFijos = 6
    RS.MoveFirst
    'TALLAS
    For i = 1 To RS.RecordCount
        'For iCampo = iCamposFijos To rs.Fields.Count - 1
        For iCampo = iCamposFijos To RS.Fields.Count - 3
            Set Campo = RS(iCampo)
            Printer.Print "   ^FO" & iFil & "," & iCol & "^A0R,31,25^CI13^FR^FD" & Campo.Value & "^FS"
            iCol = iCol + 99
        Next
        iFil = iFil - 55
        iCol = 732
        RS.MoveNext
    Next
    
    RS.MoveFirst
    iFil = 495
    
    Open "c:\formato.txt" For Output As #1
    Plin "   ^XA"
    Plin "   ^PRC "
    Plin "   ^LH0,0^FS"
    Plin "   ^LL1261"
    Plin "   ^MD0"
    Plin "   ^MNY"
    Plin "   ^LH0,0^FS"
    
    For i = 1 To RS.RecordCount
            Plin "   ^FO" & iFil & ",22^A0R,33,26^CI13^FR^FD" & RS!cod_fabrica & "-" & RS!cod_ordpro & "^FS"
            Plin "   ^FO" & iFil & ",232^A0R,32,26^CI13^FR^FD" & Trim(RS!cod_estcli) & "^FS"
            Plin "   ^FO" & iFil & ",389^A0R,31,26^CI13^FR^FD" & Trim(RS!des_present) & "^FS"
            Plin "   ^FO" & iFil & ",602^A0R,32,26^CI13^FR^FD" & Trim(RS!cod_calidad) & "^FS"
            iFil = iFil - 55
            RS.MoveNext
    Next
    
    Close #1

    RS.MoveFirst
    iFil = 495
    
    For i = 1 To RS.RecordCount
        Printer.Print "   ^FO" & iFil & ",22^A0R,33,26^CI13^FR^FD" & RS!cod_fabrica & "-" & RS!cod_ordpro & "^FS"
        Printer.Print "   ^FO" & iFil & ",232^A0R,32,26^CI13^FR^FD" & Trim(RS!cod_estcli) & "^FS"
        Printer.Print "   ^FO" & iFil & ",389^A0R,31,26^CI13^FR^FD" & Trim(RS!des_present) & "^FS"
        Printer.Print "   ^FO" & iFil & ",602^A0R,32,26^CI13^FR^FD" & Trim(RS!cod_calidad) & "^FS"
        iFil = iFil - 55
        RS.MoveNext
    Next
    Printer.Print "   ^FO713,13^A0R,32,26^CI13^FR^FDTOTAL PRENDAS:^FS"
    Printer.Print "   ^FO655,98^A0R,44,35^CI13^FR^FD" & sTotalCaja & "^FS"
    Printer.Print "   ^FO633,5^GB0,1249,4^FS"
    Printer.Print "   ^FO575,5^GB0,1249,4^FS"
    Printer.Print "   ^PQ1,0,0,N"
    Printer.Print "   ^XZ"
    Printer.Print " "
    Printer.EndDoc
End If
Exit Sub
errImpresion:
    Set RS = Nothing
    MsgBox Err.Description
End Sub

Sub Plin(ByVal Text)
If IsNull(Text) Then
       Text = ""
    End If
    Print #1, Text
    ilin = ilin + 1
End Sub

Private Sub ELIMINAR()

On Error GoTo errGrabar

If GridEX1.RowCount = 0 Then
    MsgBox "No hay registros para eliminar", vbExclamation
    Exit Sub
End If

If Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) = "" Then
    MsgBox "Debe seleccionar un registro", vbExclamation
End If

strSQL = "CF_MAN_CAJA_PRE_DESPACHO 'D','" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','',''"
         
     If (MsgBox("¿Esta seguro de eliminar el registro " & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "?", vbYesNo, "Consulta")) = vbYes Then
        ExecuteCommandSQL cCONNECT, strSQL
        MsgBox ("Se elimino correctamente"), vbInformation
            
      End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Eliminar"

End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
 Select Case ActionName
     
      Case "GRABAR"
            Call Grabar
            'Frame1.Visible = False
            'i = GridEX1.Row
            'DTPicker1.Value = Date
            'Buscar
            'GridEX1.Row = i
            
      Case "CANCELAR"
            Frame1.Visible = False
    End Select

txtCodModulo = ""
txtDesModulo = ""
txtObservacion = ""

End Sub

Private Sub Grabar()
On Error GoTo errGrabar
Dim RS As ADODB.Recordset
If Trim(txtCodModulo) = "" Then
    MsgBox "Debe ingresar el módulo", vbExclamation
End If

strSQL = "CF_MAN_CAJA_PRE_DESPACHO '" & sTipo & "','" & IIf(Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) = "", "", Trim$(GridEX1.Value(GridEX1.Columns("id").Index))) & "','" & Trim(txtCodModulo) & "','" & Trim(txtObservacion) & "'"
         
     If (MsgBox("¿Esta seguro?", vbYesNo, "Consulta")) = vbYes Then
        Set RS = GetDataSet(cCONNECT, strSQL)
        MsgBox ("Se grabó correctamente"), vbInformation
        lId = 0
        If Not RS Is Nothing Then
            lId = RS!id
            optCaja = True
            txtId_Caja = lId
            Buscar
        End If
        Frame1.Visible = False
        'i = GridEX1.Row
        DTPicker1.Value = Date
        Call FunctButt1_ActionClick(0, 0, "DETALLE")

      End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Grabar"

End Sub

Private Sub FunctButt3_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Dim i As Integer
Dim mensaje As String
Dim fec As String
Dim id As String

id = Trim$(GridEX1.Value(GridEX1.Columns("id").Index))
    Select Case ActionName
        Case "ACEPTAR"
            If PROC = "REALIZAR" Then
                If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) <> "P" And Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) <> "R" Then
                    MsgBox "Estado de caja no permite accion ", vbCritical, "Aviso"
                    Exit Sub
                End If
                
                
                 fec = Trim$(Trim$(DTPicker2.Value))
                If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) = "P" Then
                    'call Realizar(1)
                    mensaje = " Realizar Caja ?"
                    Call Realizar(1, id, fec, mensaje)
                Else
                    'Call Realizar(2)
                    mensaje = " Revertir Realización de Caja ?"
                    Call Realizar(2, id, fec, mensaje)
                End If
            Else
                If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) <> "R" And Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) <> "T" Then
                    MsgBox "Estado de caja no permite accion ", vbCritical, "Aviso"
                    Exit Sub
                End If
                
                 fec = Trim$(Trim$(DTPicker2.Value))
                If Trim$(GridEX1.Value(GridEX1.Columns("flg_status").Index)) = "R" Then
                    'Call Terminar(1)
                    mensaje = " Terminar Caja ?"
                    Call Terminar(1, id, fec, mensaje)
                Else
                    'Call Terminar(2)
                    mensaje = " Revertir Terminación de Caja ?"
                    Call Terminar(2, id, fec, mensaje)
                End If
            End If
            Frafecha.Visible = False
            i = GridEX1.Row
            Buscar
            GridEX1.Row = i
            
            
            
        Case "CANCELAR"
            Frafecha.Visible = False
    End Select
End Sub



Private Sub FunctButt4_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "GENERARBARRA"
            PROC = ActionName
            Call Mostrar(False, "Generar Caja realizada Barra")
    End Select
End Sub



Private Sub TxtCodBarra_KeyPress(KeyAscii As Integer)
    If KeyAscii = "13" Then
''        If DtpFechaBarra.Visible = True Then
''            DtpFechaBarra.SetFocus
''        Else
''            CmdRealiTer.SetFocus
''        End If
         CmdRealiTer.SetFocus
    End If
End Sub

Private Sub txtCodModulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtCodModulo.Text) = "" Then
            Call Me.BUSCA_MODULO(3)
        Else
            'txtCodModulo = Format(txtCodModulo, "000")
            Call Me.BUSCA_MODULO(3)
        End If
    End If
End Sub

Public Sub BUSCA_MODULO(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    strSQL = "SELECT descripcion as 'Descripción' FROM Ac_Modulos_Produccion WHERE rtrim(cod_modulo) like '%" & Trim(Me.txtCodModulo.Text) & "%' ORDER BY cod_modulo"
                    Me.txtDesModulo.Text = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral1
                    Dim RS As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT cod_modulo as 'Código', descripcion as 'Descripción' FROM Ac_Modulos_Produccion WHERE rtrim(cod_modulo)<> '' and descripcion LIKE '%" & Trim(Me.txtDesModulo.Text) & "%' ORDER BY cod_modulo"
                    Else
                        oTipo.sQuery = "SELECT cod_modulo as 'Código', descripcion as 'Descripción' FROM Ac_Modulos_Produccion where rtrim(cod_modulo) <> '' and rtrim(cod_modulo) like '%" & Trim(Me.txtCodModulo.Text) & "%' ORDER BY cod_modulo"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If codigo <> "" Then
                        Me.txtCodModulo.Text = Trim(codigo)
                        Me.txtDesModulo.Text = Trim(descripcion)
                    End If
                    Set oTipo = Nothing
                    Set RS = Nothing
    End Select
    codigo = "": descripcion = ""
    Me.txtObservacion.SetFocus
End Sub

Private Sub Realizar(i As Integer, id As String, fec As String, mensaje As String)
'Dim mensaje As String
On Error GoTo errGrabar



'If Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) = "" Then
'    MsgBox "Debe seleccionar un registro", vbExclamation
'End If

If Trim$(id) = "" Then
    MsgBox "Debe seleccionar un registro", vbExclamation
End If

    If i = 1 Then
    Dim s As String
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REALIZACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','" & Trim$(Trim$(DTPicker2.Value)) & "'"
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REALIZACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','" & Trim$(Trim$(fec)) & "'"
        strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REALIZACION '" & Trim$(id) & "','" & Trim$(Trim$(fec)) & "'"
    Else
        ''strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REVIERTE_REALIZACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "'"
        strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REVIERTE_REALIZACION '" & Trim$(id) & "'"
    End If
         
    'mensaje = IIf(i = 1, "Realizar", "Revertir Realización de")
    
    If Trim(mensaje) <> "" Then
        If (MsgBox("¿Esta seguro de " & mensaje & "", vbYesNo, "Consulta")) = vbYes Then
           ExecuteCommandSQL cCONNECT, strSQL
           MsgBox ("Proceso efectuado con éxito"), vbInformation
         End If
    Else
        ExecuteCommandSQL cCONNECT, strSQL
    End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Realizar"
End Sub


Private Sub Terminar(i As Integer, id As String, fec As String, mensaje As String)
'Dim mensaje As String
On Error GoTo errGrabar

'If GridEX1.RowCount = 0 Then
'    MsgBox "No hay registros", vbExclamation
'    Exit Sub
'End If

''If Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) = "" Then
''    MsgBox "Debe seleccionar un registro", vbExclamation
''End If

If Trim$(id) = "" Then
    MsgBox "Debe seleccionar un registro", vbExclamation
End If

    If i = 1 Then
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_TERMINACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','" & Trim$(GridEX1.Value(GridEX1.Columns("fec_realizacion").Index)) & "'"
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_TERMINACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','" & Trim$(DTPicker2.Value) & "'"
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_TERMINACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "','" & Trim$(fec) & "'"
        strSQL = "CF_MAN_CAJA_PRE_DESPACHO_TERMINACION '" & Trim$(id) & "','" & Trim$(fec) & "'"
    Else
        'strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REVIERTE_TERMINACION '" & Trim$(GridEX1.Value(GridEX1.Columns("id").Index)) & "'"
        strSQL = "CF_MAN_CAJA_PRE_DESPACHO_REVIERTE_TERMINACION '" & Trim$(id) & "'"
    End If
         
         
    'mensaje = IIf(i = 1, "Terminar", "Revertir Terminación de")
    
     'If (MsgBox("¿Esta seguro de " & mensaje & " caja?", vbYesNo, "Consulta")) = vbYes Then
    If Trim(mensaje) <> "" Then
        If (MsgBox("¿Esta seguro de " & mensaje & "", vbYesNo, "Consulta")) = vbYes Then
            ExecuteCommandSQL cCONNECT, strSQL
           MsgBox ("Proceso efectuado con éxito"), vbInformation
              
         End If
    Else
        ExecuteCommandSQL cCONNECT, strSQL
    End If

Exit Sub
errGrabar:
    MsgBox Err.Description, vbCritical, "Terminar"
End Sub

Private Sub txtObservacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = "13" Then
        If Trim(txtObservacion.Text) = "" Then
            FunctButt2.SetFocus
        End If
    End If
End Sub
