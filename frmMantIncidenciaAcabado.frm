VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmMantIncidenciaAcabado 
   Caption         =   "Registro de Incidencia"
   ClientHeight    =   7230
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   ScaleHeight     =   7230
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraLista 
      Caption         =   "Lista"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2865
      Left            =   60
      TabIndex        =   25
      Top             =   0
      Width           =   9060
      Begin GridEX20.GridEX gexLista 
         Height          =   2535
         Left            =   120
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   240
         Width           =   8790
         _ExtentX        =   15505
         _ExtentY        =   4471
         Version         =   "2.0"
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmMantIncidenciaAcabado.frx":0000
         FormatStyle(2)  =   "frmMantIncidenciaAcabado.frx":0138
         FormatStyle(3)  =   "frmMantIncidenciaAcabado.frx":01E8
         FormatStyle(4)  =   "frmMantIncidenciaAcabado.frx":029C
         FormatStyle(5)  =   "frmMantIncidenciaAcabado.frx":0374
         FormatStyle(6)  =   "frmMantIncidenciaAcabado.frx":042C
         FormatStyle(7)  =   "frmMantIncidenciaAcabado.frx":050C
         ImageCount      =   0
         PrinterProperties=   "frmMantIncidenciaAcabado.frx":052C
      End
   End
   Begin VB.Frame Frame1 
      Height          =   3615
      Left            =   60
      TabIndex        =   13
      Top             =   2880
      Width           =   9075
      Begin VB.TextBox txtModulo 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1440
         TabIndex        =   5
         Top             =   1140
         Width           =   1455
      End
      Begin VB.TextBox txtOP 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7200
         TabIndex        =   7
         Top             =   1140
         Width           =   1455
      End
      Begin VB.TextBox txtOperarios 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4860
         MaxLength       =   5
         TabIndex        =   6
         Top             =   1140
         Width           =   1455
      End
      Begin VB.TextBox txtCodigoIncidencia 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1440
         TabIndex        =   8
         Top             =   1980
         Width           =   735
      End
      Begin VB.TextBox txtResponsableIncidencia 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   2280
         TabIndex        =   9
         Top             =   1980
         Width           =   3135
      End
      Begin VB.TextBox txtMotivoIncidencia 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   5520
         TabIndex        =   10
         Top             =   1980
         Width           =   3135
      End
      Begin VB.TextBox txtDescripcionIncidencia 
         Appearance      =   0  'Flat
         Height          =   1125
         Left            =   1440
         MaxLength       =   256
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Top             =   2340
         Width           =   7215
      End
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   315
         Left            =   4860
         TabIndex        =   2
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         Format          =   112066561
         CurrentDate     =   43319
      End
      Begin MSComCtl2.DTPicker dtpHoraInicio 
         Height          =   375
         Left            =   1440
         TabIndex        =   3
         Top             =   660
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   112066562
         CurrentDate     =   43319
      End
      Begin MSComCtl2.DTPicker dtpHoraFin 
         Height          =   375
         Left            =   4860
         TabIndex        =   4
         Top             =   675
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   112066562
         CurrentDate     =   43319
      End
      Begin MSComCtl2.DTPicker dtpAnoMes 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "MMM yyyy"
         Format          =   112066563
         CurrentDate     =   38983
      End
      Begin VB.Label Label1 
         Caption         =   "Año Mes"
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
         Left            =   360
         TabIndex        =   24
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label3 
         Caption         =   "Módulo"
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
         Left            =   375
         TabIndex        =   23
         Top             =   1110
         Width           =   615
      End
      Begin VB.Label Label4 
         Caption         =   "Fecha"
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
         Left            =   3315
         TabIndex        =   22
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label5 
         Caption         =   "Hora Inicio"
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
         Left            =   360
         TabIndex        =   21
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label6 
         Caption         =   "Hora Fin"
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
         Left            =   3300
         TabIndex        =   20
         Top             =   735
         Width           =   855
      End
      Begin VB.Label Label7 
         Caption         =   "Cant. Operarios"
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
         Left            =   3300
         TabIndex        =   19
         Top             =   1170
         Width           =   1335
      End
      Begin VB.Label Label8 
         Caption         =   "OP"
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
         Left            =   6735
         TabIndex        =   18
         Top             =   1200
         Width           =   375
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   9000
         Y1              =   1620
         Y2              =   1620
      End
      Begin VB.Label Label12 
         Caption         =   "Código"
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
         Left            =   1440
         TabIndex        =   17
         Top             =   1740
         Width           =   615
      End
      Begin VB.Label Label13 
         Caption         =   "Reponsable"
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
         Left            =   2280
         TabIndex        =   16
         Top             =   1740
         Width           =   1455
      End
      Begin VB.Label Label14 
         Caption         =   "Motivo"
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
         Left            =   5520
         TabIndex        =   15
         Top             =   1740
         Width           =   615
      End
      Begin VB.Label Label15 
         Caption         =   "Descripción Incidencia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   195
         TabIndex        =   14
         Top             =   2340
         Width           =   1095
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   720
      TabIndex        =   12
      Top             =   6600
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   900
      Custom          =   $"frmMantIncidenciaAcabado.frx":0704
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   9195
      Top             =   75
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmMantIncidenciaAcabado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sCodigoIncidencia As String
Public sResponsableIncidencia As String
Public sMotivoIncidencia As String
Public sCodigoModulo As String
Public smodulo As String
Dim sTipo As String
Dim STRsql As String
Dim NroInicidencia As String
Dim sMinutos As String
Dim sHorasParo As Variant
Dim Minutos As Double
    
Private Sub Form_Load()
    dtpAnoMes.Value = Date
    dtpFecha.Value = Date
    Call INHABILITA_DATOS
    Call CARGA_GRID
    HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
End Sub

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "ADICIONAR"
            sTipo = "I"
            Call LIMPIA_DATOS
            Call HABILITA_DATOS
            dtpHoraInicio.SetFocus
            gexLista.Enabled = False
            HabilitaMant Me.FunctButt1, "GRABAR/DESHACER"
            
        Case "MODIFICAR"
            If gexLista.RowCount = 0 Then Exit Sub
            sTipo = "U"
            Call HABILITA_DATOS
            txtDescripcionIncidencia.SetFocus
            gexLista.Enabled = False
            HabilitaMant Me.FunctButt1, "GRABAR/DESHACER"
            
        Case "ELIMINAR"
            If gexLista.RowCount = 0 Then Exit Sub
             
            If MsgBox("¿Esta usted seguro de eliminar el registro seleccionado?", vbYesNo + vbQuestion, "Mensaje") = vbYes Then
                sTipo = "D"
                Call SALVAR_DATOS
                Call CARGA_GRID
                sTipo = ""
            End If
            
        Case "GRABAR"
            Call SALVAR_DATOS
            Call CARGA_GRID
            Call INHABILITA_DATOS
            gexLista.Enabled = True
            HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
          
        Case "DESHACER"
            Call LIMPIA_DATOS
            Call CARGA_DATOS
            Call INHABILITA_DATOS
            gexLista.Enabled = True
            HabilitaMant Me.FunctButt1, "ADICIONAR/MODIFICAR/ELIMINAR"
            sTipo = ""
            
         Case "SALIR"
            Unload Me
    End Select
End Sub

Private Sub gexLista_Click()
    If gexLista.RowCount = 0 Then Exit Sub
    Call CARGA_DATOS
End Sub

Private Sub gexLista_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
    If gexLista.RowCount = 0 Then Exit Sub
    Call CARGA_DATOS
End Sub

Private Sub txtCodigoIncidencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Dim frmIncid As New frmMotivosIncidencia
        Set frmIncid.oParent = Me
        sCodigoIncidencia = ""
        sResponsableIncidencia = ""
        sMotivoIncidencia = ""
        frmIncid.Show 1

        If Len(Trim(sCodigoIncidencia)) > 0 Then
            txtCodigoIncidencia = sCodigoIncidencia
            txtResponsableIncidencia = sResponsableIncidencia
            txtMotivoIncidencia = sMotivoIncidencia
        End If
        
        txtDescripcionIncidencia.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub txtModulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Dim frmMod As New frmModulos
        Set frmMod.oParent = Me
        sCodigoModulo = ""
        smodulo = ""
        frmMod.Show 1

        If Len(Trim(sCodigoModulo)) > 0 Then txtModulo = smodulo
        txtOperarios.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub

Public Sub LIMPIA_DATOS()
  txtModulo.Text = ""
  txtOP.Text = ""
  txtOperarios.Text = ""
  txtCodigoIncidencia.Text = ""
  txtResponsableIncidencia.Text = ""
  txtMotivoIncidencia.Text = ""
  txtDescripcionIncidencia.Text = ""
End Sub

Public Sub HABILITA_DATOS()
    If sTipo <> "U" Then
        dtpAnoMes.Enabled = True
        dtpFecha.Enabled = True
        dtpHoraInicio.Enabled = True
        dtpHoraFin.Enabled = True
    End If
End Sub

Public Sub INHABILITA_DATOS()
    dtpAnoMes.Enabled = False
    dtpFecha.Enabled = False
    dtpHoraInicio.Enabled = False
    dtpHoraFin.Enabled = False
End Sub

Sub CARGA_GRID()
    STRsql = "usp_Incidencias_Acabados 'V'"
    Set gexLista.ADORecordset = CargarRecordSetDesconectado(STRsql, cCONNECT)
    SetGeneralGridEX gexLista, 0, 1
    Call Configurar_Grid
    
    If gexLista.RowCount > 0 Then
        gexLista.Enabled = True
    Else
        gexLista.Enabled = False
    End If
End Sub

Public Sub CARGA_DATOS()
    If Me.gexLista.RowCount > 0 Then
        NroInicidencia = gexLista.Value(gexLista.Columns("N_Incidencia").Index)
        dtpFecha.Value = IIf(gexLista.Value(gexLista.Columns("Fecha").Index) = "", Date, gexLista.Value(gexLista.Columns("Fecha").Index))
        dtpHoraInicio.Value = IIf(gexLista.Value(gexLista.Columns("Hora_Inicio").Index) = "", Date, gexLista.Value(gexLista.Columns("Hora_Inicio").Index))
        dtpHoraFin.Value = IIf(gexLista.Value(gexLista.Columns("Hora_Fin").Index) = "", Date, gexLista.Value(gexLista.Columns("Hora_Fin").Index))
        txtModulo.Text = gexLista.Value(gexLista.Columns("Des_Modulo").Index)
        txtOperarios.Text = gexLista.Value(gexLista.Columns("Operarios").Index)
        txtOP.Text = gexLista.Value(gexLista.Columns("OP").Index)
        txtCodigoIncidencia.Text = gexLista.Value(gexLista.Columns("Codigo_Incidencia").Index)
        txtDescripcionIncidencia.Text = gexLista.Value(gexLista.Columns("Descripcion_Incidencia").Index)
        txtResponsableIncidencia.Text = gexLista.Value(gexLista.Columns("Responsable").Index)
        txtMotivoIncidencia.Text = gexLista.Value(gexLista.Columns("Motivo").Index)
        sCodigoModulo = gexLista.Value(gexLista.Columns("Modulo").Index)
    Else
        Call LIMPIA_DATOS
    End If
End Sub

Sub SALVAR_DATOS()
    Dim Con As New ADODB.Connection
    On Error GoTo Salvar_DatosErr
    
    txtOperarios.Text = IIf(txtOperarios.Text = "", 0, txtOperarios.Text)
    sMinutos = "": sHorasParo = "": Minutos = 0
    sMinutos = Format(TimeValue(dtpHoraFin.Value) - TimeValue(dtpHoraInicio.Value), "hh:mm:ss")
    Minutos = ((CDbl(Left(sMinutos, 2)) * 60) + CDbl(Mid(sMinutos, 4, 2))) * CDbl(txtOperarios.Text)
    sHorasParo = Round(((CInt(Left(sMinutos, 2) * 60) + (CInt(Mid(sMinutos, 4, 2))) + Round(CDbl(Right(sMinutos, 2)), 2)) / 60) * CDbl(txtOperarios), 2)
    
    Con.ConnectionString = cCONNECT
    Con.Open
    STRsql = "usp_Incidencias_Acabados '" & sTipo & "','" & NroInicidencia & "','" & Year(dtpAnoMes.Value) & "','" & Month(dtpAnoMes.Value) & "','" & dtpFecha.Value & "','" & sCodigoModulo & "','" & Format(dtpHoraInicio.Value, "dd/mm/yyyy hh:mm:ss") & "','" & Format(dtpHoraFin.Value, "dd/mm/yyyy hh:mm:ss") & "','" & CDbl(txtOperarios.Text) & "','" & txtOP.Text & "','" & txtCodigoIncidencia.Text & "','" & txtDescripcionIncidencia.Text & "'," & Minutos & "," & sHorasParo & ",'" & vusu & "' "
    Con.Execute STRsql
    
    Exit Sub
Salvar_DatosErr:
    Set Con = Nothing
    ErrorHandler Err, "Salvar_Datos"
End Sub

Public Sub Configurar_Grid()
  gexLista.Columns("N_Incidencia").width = 1000
  gexLista.Columns("Ano").width = 600
  gexLista.Columns("Des_Modulo").width = 1500
  gexLista.Columns("Mes").width = 600
  gexLista.Columns("Fecha").width = 1000
  gexLista.Columns("Operarios").width = 900
  gexLista.Columns("OP").width = 900
  gexLista.Columns("Semana").width = 800
  
  gexLista.Columns("Ano").Caption = "Año"
  gexLista.Columns("N_Incidencia").Caption = "Incidencia"
  gexLista.Columns("Des_Modulo").Caption = "Módulo"
  gexLista.Columns("Descripcion_Incidencia").Caption = "Descripcion"
  
  gexLista.Columns("Modulo").Visible = False
  gexLista.Columns("Hora_Inicio").Visible = False
  gexLista.Columns("Hora_Fin").Visible = False
  gexLista.Columns("Codigo_Incidencia").Visible = False
  gexLista.Columns("Minutos").Visible = False
  gexLista.Columns("Horas_Paro").Visible = False
  gexLista.Columns("Usuario_Registro").Visible = False
  gexLista.Columns("Fecha_Registro").Visible = False
  
End Sub

Private Sub TxtOP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCodigoIncidencia.SetFocus
End Sub

Private Sub txtOperarios_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtOP.SetFocus
    If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8) Then KeyAscii = 0
End Sub
