VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "FuncButt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmIngresosSemanalesAlmacenPreSaldos 
   Caption         =   "Ingresos Semanales en Almacen Pre Saldos"
   ClientHeight    =   6090
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11430
   LinkTopic       =   "Form1"
   ScaleHeight     =   6090
   ScaleWidth      =   11430
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraSemana 
      Caption         =   "Semana"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11280
      Begin VB.TextBox txtAnhioSem 
         Height          =   285
         Left            =   765
         TabIndex        =   5
         Top             =   360
         Width           =   540
      End
      Begin VB.TextBox txtSemana 
         Height          =   300
         Left            =   2250
         TabIndex        =   4
         Top             =   360
         Width           =   465
      End
      Begin FunctionsButtons.FunctButt FunctButt1 
         Height          =   495
         Left            =   9840
         TabIndex        =   2
         Top             =   240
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
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Año:"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   435
         Width           =   330
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Semana :"
         Height          =   195
         Left            =   1530
         TabIndex        =   7
         Top             =   435
         Width           =   675
      End
      Begin VB.Label lblFecha 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Enabled         =   0   'False
         ForeColor       =   &H80000008&
         Height          =   285
         Left            =   3360
         TabIndex        =   6
         Top             =   360
         Width           =   3420
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4215
      Left            =   0
      TabIndex        =   1
      Top             =   1200
      Width           =   11325
      _ExtentX        =   19976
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
      ImagePicture1   =   "frmIngresosSemanalesAlmacenPreSaldos.frx":0000
      DataMode        =   1
      ColumnHeaderHeight=   285
      ColumnsCount    =   2
      Column(1)       =   "frmIngresosSemanalesAlmacenPreSaldos.frx":0352
      Column(2)       =   "frmIngresosSemanalesAlmacenPreSaldos.frx":041A
      FormatStylesCount=   8
      FormatStyle(1)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":04BE
      FormatStyle(2)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":05F6
      FormatStyle(3)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":06A6
      FormatStyle(4)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":075A
      FormatStyle(5)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":0832
      FormatStyle(6)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":08EA
      FormatStyle(7)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":09CA
      FormatStyle(8)  =   "frmIngresosSemanalesAlmacenPreSaldos.frx":0E82
      ImageCount      =   1
      ImagePicture(1) =   "frmIngresosSemanalesAlmacenPreSaldos.frx":12CE
      PrinterProperties=   "frmIngresosSemanalesAlmacenPreSaldos.frx":1620
   End
   Begin FunctionsButtons.FunctButt FunctButt2 
      Height          =   510
      Left            =   4440
      TabIndex        =   3
      Top             =   5520
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmIngresosSemanalesAlmacenPreSaldos.frx":17F8
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmIngresosSemanalesAlmacenPreSaldos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public cod_almacen As String
Public Codigo As String
Public Descripcion As String

Dim strSQL As String



Private Sub Form_Load()
    Me.BUSCAR
    strSQL = "SELECT ANO+SEMANA FROM TG_ANOSEM WHERE GETDATE() BETWEEN Fec_Inicio AND Fec_Fin"
    strSQL = DevuelveCampo(strSQL, cCONNECT)
    Me.txtAnhioSem.Text = Mid(strSQL, 1, 4)
    Me.txtSemana.Text = Mid(strSQL, 5, 2)
    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))

End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
Select Case ActionName
  Case "BUSCAR"
    BUSCAR
  Case "SALIR"
    Unload Me
End Select
End Sub


Public Sub BUSCAR()
On Error GoTo Err_Buscar
    
strSQL = "EXEC Cf_Muestra_Movimientos_Semanales_por_Tipo_Almacen  '" & cod_almacen & "','" & Me.txtAnhioSem & "','" & Me.txtSemana & "','" & "EPS" & "'"

                                            
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(strSQL, cCONNECT)


GridEX1.FrozenColumns = 4
GridEX1.Columns("Calidad").Width = 400



  
Exit Sub
Err_Buscar:
    MsgBox Err.Description, vbCritical + vbOKOnly, "Stock Pre Saldos"
End Sub

Private Sub FunctButt2_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
  Select Case ActionName
    Case "IMPRIMIR"
        Reporte
    Case "SALIR"
        Unload Me
  End Select
End Sub


Sub Reporte()
Dim strSQL As String
Dim sRuta_Logo As String
Dim rs As New ADODB.Recordset
Dim oo As Object

On Error GoTo ErrorImpresion

    strSQL = "SELECT Ruta_Logo = ISNULL(Ruta_Logo,'') FROM SEGURIDAD..SEG_EMPRESAS WHERE COD_EMPRESA='" & vemp & "'"
    sRuta_Logo = DevuelveCampo(strSQL, cCONNECT)
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open vRuta & "\RptIngresosSemanalesAlmacenPreSaldos.XLT"
    
    oo.Visible = True
    oo.Run "REPORTE", GridEX1.ADORecordset, "Año: " & Me.txtAnhioSem & "  Semana : " & Me.txtSemana, sRuta_Logo
    oo.Visible = True
    Set oo = Nothing
    Screen.MousePointer = vbNormal

    
Exit Sub
Resume
ErrorImpresion:
    Set oo = Nothing
    Set rs = Nothing
    Screen.MousePointer = vbNormal
    MsgBox "Hubo error en la impresion del Reporte " & Err.Description, vbCritical, "Impresion"
End Sub

Private Sub txtAnhioSem_GotFocus()
    SelectionText txtAnhioSem
End Sub

Private Sub txtAnhioSem_KeyPress(KeyAscii As Integer)
    lblFecha.Caption = ""
    If KeyAscii = 13 Then
        Me.txtSemana.SetFocus
    Else
        Call SoloNumeros(Me.txtAnhioSem, KeyAscii, False, 0, 4)
    End If
End Sub

Private Sub txtSemana_GotFocus()
    SelectionText txtSemana
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    lblFecha.Caption = ""
    If KeyAscii = 13 Then
        If Trim(Me.txtSemana.Text) = "" Then
            Call Me.BUSCA_SEMANA(3)
        Else
            Call Me.BUSCA_SEMANA(1)
            Me.FunctButt1.SetFocus
        End If
    Else
        Call SoloNumeros(Me.txtSemana, KeyAscii, False, 0, 2)
    End If
End Sub

Public Sub BUSCA_SEMANA(tipo As Integer)
    Select Case tipo
        Case 1:
                    strSQL = "SELECT 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' AND SEMANA = '" & Me.txtSemana.Text & "' order by Fec_Inicio"
                    Me.lblFecha.Caption = Trim(DevuelveCampo(strSQL, cCONNECT))
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If tipo = 2 Then
                        'oTipo.sQuery = "SELECT Semana, CONVERT(VARCHAR,Fec_Inicio,103) + ' - ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '2002'"
                    Else
                        oTipo.sQuery = "SELECT Semana, 'Del :' + CONVERT(VARCHAR,Fec_Inicio,103) + ' al ' + CONVERT(VARCHAR,Fec_Fin,103) AS 'Intervalo' FROM TG_ANOSEM WHERE Ano = '" & Me.txtAnhioSem.Text & "' order by Fec_Inicio"
                    End If
                    
                    oTipo.Cargar_Datos
                    oTipo.Show 1
                    If Codigo <> "" Then
                        Me.txtSemana.Text = Trim(Codigo)
                        Me.lblFecha.Caption = Trim(Descripcion)
                        Codigo = "": Descripcion = ""
                        
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
    Me.FunctButt1.SetFocus
End Sub

