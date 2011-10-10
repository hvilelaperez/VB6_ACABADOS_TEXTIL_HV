VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmConsEmiStickerPrenda 
   Caption         =   "CONSULTA Y EMISION STICKERS POR PRENDA"
   ClientHeight    =   6735
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10845
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   10845
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1275
      Left            =   30
      TabIndex        =   11
      Top             =   0
      Width           =   2235
      Begin VB.OptionButton optSolicitud 
         Caption         =   "Solicitud de Impresion"
         Height          =   195
         Left            =   150
         TabIndex        =   13
         Top             =   630
         Width           =   2025
      End
      Begin VB.OptionButton optFabrica 
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   300
         Value           =   -1  'True
         Width           =   1185
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   495
      Left            =   9570
      TabIndex        =   17
      Top             =   90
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
   Begin GridEX20.GridEX GridEX1 
      Height          =   4755
      Left            =   30
      TabIndex        =   18
      Top             =   1380
      Width           =   10755
      _ExtentX        =   18971
      _ExtentY        =   8387
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      Options         =   8
      RecordsetType   =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ImageCount      =   1
      ImagePicture1   =   "frmConsEmiStickerPrenda.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmConsEmiStickerPrenda.frx":0352
      Column(2)       =   "frmConsEmiStickerPrenda.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmConsEmiStickerPrenda.frx":04BE
      FormatStyle(2)  =   "frmConsEmiStickerPrenda.frx":05F6
      FormatStyle(3)  =   "frmConsEmiStickerPrenda.frx":06A6
      FormatStyle(4)  =   "frmConsEmiStickerPrenda.frx":075A
      FormatStyle(5)  =   "frmConsEmiStickerPrenda.frx":0832
      FormatStyle(6)  =   "frmConsEmiStickerPrenda.frx":08EA
      FormatStyle(7)  =   "frmConsEmiStickerPrenda.frx":09CA
      FormatStyle(8)  =   "frmConsEmiStickerPrenda.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmConsEmiStickerPrenda.frx":12CE
      PrinterProperties=   "frmConsEmiStickerPrenda.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   525
      Left            =   2730
      TabIndex        =   19
      Top             =   6180
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   926
      Custom          =   $"frmConsEmiStickerPrenda.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1200
      ControlHeigth   =   500
      ControlSeparator=   110
   End
   Begin VB.Frame fraFabricaNP 
      Height          =   1275
      Left            =   2280
      TabIndex        =   0
      Top             =   0
      Width           =   7185
      Begin VB.TextBox txtCodPresentacion 
         Height          =   285
         Left            =   1380
         MaxLength       =   5
         TabIndex        =   7
         Top             =   870
         Width           =   375
      End
      Begin VB.TextBox txtNomPresentacion 
         Height          =   285
         Left            =   1770
         TabIndex        =   6
         Top             =   870
         Width           =   5310
      End
      Begin VB.TextBox txtEstilo 
         Height          =   285
         Left            =   1770
         TabIndex        =   5
         Top             =   570
         Width           =   5310
      End
      Begin VB.TextBox TxtOP 
         Height          =   285
         Left            =   840
         MaxLength       =   5
         TabIndex        =   4
         Top             =   570
         Width           =   915
      End
      Begin VB.TextBox txtAbr_Fabrica 
         Height          =   285
         Left            =   840
         MaxLength       =   5
         TabIndex        =   3
         Top             =   240
         Width           =   585
      End
      Begin VB.TextBox txtNom_Fabrica 
         Height          =   285
         Left            =   1770
         TabIndex        =   2
         Top             =   240
         Width           =   5310
      End
      Begin VB.CommandButton cmdBuscaFabrica 
         Caption         =   "..."
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   240
         Width           =   330
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Presentacion"
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   915
         Width           =   930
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Fabrica"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   285
         Width           =   525
      End
   End
   Begin VB.Frame fraSolicitud 
      Height          =   1275
      Left            =   2280
      TabIndex        =   14
      Top             =   0
      Visible         =   0   'False
      Width           =   7185
      Begin VB.TextBox txtNroSolicitud 
         Height          =   285
         Left            =   1170
         MaxLength       =   5
         TabIndex        =   15
         Top             =   210
         Width           =   1935
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Nro Solicitud"
         Height          =   195
         Left            =   150
         TabIndex        =   16
         Top             =   255
         Width           =   900
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   330
      Top             =   2070
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmConsEmiStickerPrenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim strSQL As String
Dim fnuevo As Boolean


Public Codigo As String
Public Descripcion As String
Public TipoAdd As String

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Call BUSCAR
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
    Case "GENSOL"
        Dim frm As New frmGenerarSolicitud
        frm.txtAbr_Fabrica.Text = txtAbr_Fabrica.Text
        frm.txtNom_Fabrica.Text = txtNom_Fabrica.Text
        frm.TxtOP.Text = TxtOP.Text
        frm.txtEstilo.Text = txtEstilo.Text
        frm.txtCodPresentacion.Text = txtCodPresentacion.Text
        frm.txtNomPresentacion.Text = txtNomPresentacion.Text
        frm.Show 1
    Case "IMPRIMIR"
        imprimir
    Case "ELISOL"
        Call ELIMINAR
    Case "SALIR"
        Call Unload(Me)
End Select
End Sub
Sub ELIMINAR()
   On Error GoTo Salvar_DatosErr
    Screen.MousePointer = vbHourglass
    Dim scod_fabrica As String
    scod_fabrica = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
    
    strSQL = "EXEC Ac_Actualiza_Solicitud_Generacion_Prendas 'D', " & GridEX1.Value(GridEX1.Columns("Num_Corre").Index) & " ,'" & GridEX1.Value(GridEX1.Columns("cod_fabrica").Index) & "', '" & GridEX1.Value(GridEX1.Columns("OP").Index) & "',0,'" & GridEX1.Value(GridEX1.Columns("Talla").Index) & "','0','" & vusu & "' ,'" & ComputerName & "'"
    
    ExecuteCommandSQL cCONNECT, strSQL
    Screen.MousePointer = vbDefault
    Call BUSCAR
        
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    ErrorHandler Err, "Salvar_Datos"
End Sub

Sub imprimir()
Dim BARRA As String, SIGLA As String
Dim SSUMA As Integer
Dim dato As String
Dim CNT As Long

BARRA = GridEX1.Value(GridEX1.Columns("Codigo_Inicial").Index)

Max = (GridEX1.Value(GridEX1.Columns("Codigo_Inicial").Index) + GridEX1.Value(GridEX1.Columns("Num_Prendas").Index)) - 1


For CNT = BARRA To Max
          
                
Printer.Print " "
Printer.Print "^XA"
Printer.Print "^PRC"
Printer.Print "^LH0,0^FS"
Printer.Print "^LL1261"
Printer.Print "^MD0"
Printer.Print "^MNY"
Printer.Print "^LH0, 0 ^ FS"

If BARRA = GridEX1.Value(GridEX1.Columns("Codigo_Inicial").Index) Then
    BARRA = BARRA
Else
    BARRA = BARRA + 1
End If

Printer.Print "^BY2,3.0^FO150,110^BCN,60,Y,N^FR^FD" & BARRA & "^FS"
Printer.Print "^FO250,70^A0N,28,28^CI13^FR^FDTalla: " & GridEX1.Value(GridEX1.Columns("Talla").Index) & "^FS"
Printer.Print "^FO20,70^A0N,28,28^CI13^FR^FDCombo: " & GridEX1.Value(GridEX1.Columns("Combo").Index) & "^FS"
Printer.Print "^FO20,40^A0N,28,28^CI13^FR^FDEP: " & GridEX1.Value(GridEX1.Columns("EP").Index) & "^FS"
Printer.Print "^FO250,10^A0N,28,28^CI13^FR^FDSol: " & GridEX1.Value(GridEX1.Columns("Num_Corre").Index) & "^FS"
Printer.Print "^FO20,10^A0N,28,28^CI13^FR^FD" & GridEX1.Value(GridEX1.Columns("OP").Index) & "-" & GridEX1.Value(GridEX1.Columns("Num_SecOrd").Index) & "^FS"
''Printer.Print "^FO160,360^A0N,46,42^CI13^FR^FD" & BARRA & "^FS"


BARRA = BARRA + 1



Printer.Print "^BY2,3.0^FO580,110^BCN,60,Y,N^FR^FD" & BARRA & "^FS"
Printer.Print "^FO680,70^A0N,28,28^CI13^FR^FDTalla: " & GridEX1.Value(GridEX1.Columns("Talla").Index) & "^FS"
Printer.Print "^FO450,70^A0N,28,28^CI13^FR^FDCombo: " & GridEX1.Value(GridEX1.Columns("Combo").Index) & "^FS"
Printer.Print "^FO450,40^A0N,28,28^CI13^FR^FDEP: " & GridEX1.Value(GridEX1.Columns("EP").Index) & "^FS"
Printer.Print "^FO680,10^A0N,28,28^CI13^FR^FDSol: " & GridEX1.Value(GridEX1.Columns("Num_Corre").Index) & "^FS"
Printer.Print "^FO450,10^A0N,28,28^CI13^FR^FD" & GridEX1.Value(GridEX1.Columns("OP").Index) & "-" & GridEX1.Value(GridEX1.Columns("Num_SecOrd").Index) & "^FS"

CNT = CNT + 1

Printer.Print "^XZ"
Printer.Print "^FX End of job"
Printer.Print "^XA"
Printer.Print "^IDR:ID*.*"
Printer.Print "^XZ"
Printer.EndDoc

      Next
End Sub


Private Sub optFabrica_Click()
If optFabrica.Value = True Then
    fraFabricaNP.Visible = True
    fraSolicitud.Visible = False
Else
    fraFabricaNP.Visible = False
End If
End Sub

Private Sub optSolicitud_Click()
If optSolicitud.Value = True Then
    fraSolicitud.Visible = True
    fraFabricaNP.Visible = False
Else
    fraSolicitud.Visible = False
End If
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

Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    Dim scod_fabrica As String

        strSQL = "select cod_fabrica from tg_fabrica where abr_fabrica='" & Me.txtAbr_Fabrica.Text & "'"
        scod_fabrica = DevuelveCampo(strSQL, cCONNECT)

        TxtOP.Text = Format(Trim(TxtOP.Text), "00000")
        If DevuelveCampo("select count(*) from es_Ordpro where cod_fabrica='" & scod_fabrica & "' AND cod_ordpro = '" & TxtOP.Text & "'", cCONNECT) > 0 Then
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
        FunctButt1.SetFocus
    End If
    Set oTipo = Nothing
    Set Rs = Nothing
    
    'FBBuscar.SetFocus
End Sub


Public Function BUSCAR()
On Error GoTo errores
Dim strOpcion As String
Dim scod_fabrica As String

If optFabrica.Value Then
    strOpcion = "2"
    scod_fabrica = DevuelveCampo("SELECT COD_FABRICA FROM TG_FABRICA WHERE ABR_FABRICA = '" & txtAbr_Fabrica.Text & "'", cCONNECT)
Else
    strOpcion = "1"
End If


If opcion = "1" Then

End If
strSQL = "Ac_Muestra_Solicitud_Generacion_Prendas '" & strOpcion & "','" & txtNroSolicitud.Text & "','" & scod_fabrica & "','" & TxtOP & "', '" & txtCodPresentacion & "'"


GridEX1.ClearFields
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


Exit Function
errores:
    errores Err.Number
End Function
