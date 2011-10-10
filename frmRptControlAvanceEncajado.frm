VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form frmRptControlAvanceEncajado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Reporte Control avance Encajado por Módulo y Fecha"
   ClientHeight    =   1755
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   5670
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "&Salir"
      Height          =   495
      Left            =   3720
      TabIndex        =   6
      Top             =   960
      Width           =   1335
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   495
      Left            =   3720
      TabIndex        =   5
      Top             =   240
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Height          =   1455
      Left            =   360
      TabIndex        =   0
      Top             =   120
      Width           =   2895
      Begin MSComCtl2.DTPicker dtpDesde 
         Height          =   375
         Left            =   1080
         TabIndex        =   3
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   104660993
         CurrentDate     =   43505
      End
      Begin MSComCtl2.DTPicker dtpHasta 
         Height          =   375
         Left            =   1080
         TabIndex        =   4
         Top             =   840
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   104660993
         CurrentDate     =   43505
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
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
         Left            =   240
         TabIndex        =   2
         Top             =   840
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Desde"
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
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   615
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   5160
      Top             =   600
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmRptControlAvanceEncajado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Public rs As ADODB.Recordset

    Public oo As Object
    Public Ruta As String

Private Sub cmdImprimir_Click()
    If dtpDesde.Value > dtpHasta.Value Then
        MsgBox "Fecha Origen NO puede ser mayor a Fecha Destino", vbCritical + vbOKOnly, "Sistema"
        dtpDesde.SetFocus
        Exit Sub
    End If
    
    Ruta = vRuta & "\rptAvanceEncajadoModuloFecha.xlt"
    Screen.MousePointer = 11
    Set oo = CreateObject("excel.application")
    oo.Workbooks.Open Ruta
    oo.Visible = True
    oo.DisplayAlerts = False

    oo.Run "Reporte", cCONNECT, dtpDesde.Value, dtpHasta.Value
    Set oo = Nothing
    Screen.MousePointer = 0

    Exit Sub
hand:
    Screen.MousePointer = 0
    ErrorHandler Err, "Reporte"
    Set oo = Nothing
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Set rs = New ADODB.Recordset
    Set rs = GetRecordset(cCONNECT, "exec usp_fechaactual")
    
    If Not rs.EOF Then
        dtpDesde.Value = rs.Fields(0)
        dtpHasta.Value = rs.Fields(0)
    End If
    
    Set rs = Nothing
End Sub
