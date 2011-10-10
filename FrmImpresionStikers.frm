VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form FrmImpresionStikers 
   Caption         =   "Impresion de Stiker Acabados"
   ClientHeight    =   6135
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6255
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   6255
   StartUpPosition =   3  'Windows Default
   Begin GridEX20.GridEX GridEX1 
      Height          =   3975
      Left            =   240
      TabIndex        =   7
      Top             =   1920
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   7011
      Version         =   "2.0"
      RecordNavigator =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      GroupByBoxVisible=   0   'False
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "FrmImpresionStikers.frx":0000
      Column(2)       =   "FrmImpresionStikers.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "FrmImpresionStikers.frx":016C
      FormatStyle(2)  =   "FrmImpresionStikers.frx":02A4
      FormatStyle(3)  =   "FrmImpresionStikers.frx":0354
      FormatStyle(4)  =   "FrmImpresionStikers.frx":0408
      FormatStyle(5)  =   "FrmImpresionStikers.frx":04E0
      FormatStyle(6)  =   "FrmImpresionStikers.frx":0598
      ImageCount      =   0
      PrinterProperties=   "FrmImpresionStikers.frx":0678
   End
   Begin VB.Frame Frame1 
      Height          =   1695
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   5895
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   495
         Left            =   4680
         TabIndex        =   10
         Top             =   1080
         Width           =   1095
      End
      Begin VB.CommandButton CmdGuardar 
         Caption         =   "&Guardar"
         Height          =   495
         Left            =   4680
         TabIndex        =   9
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton Buscar 
         Caption         =   "&Buscar"
         Height          =   495
         Left            =   4680
         TabIndex        =   8
         Top             =   120
         Width           =   1095
      End
      Begin VB.TextBox TxtItem_3 
         Height          =   375
         Left            =   1080
         MaxLength       =   20
         TabIndex        =   3
         Top             =   1200
         Width           =   3255
      End
      Begin VB.TextBox TxtItem_2 
         Height          =   375
         Left            =   1080
         MaxLength       =   20
         TabIndex        =   2
         Top             =   720
         Width           =   3255
      End
      Begin VB.TextBox TxtItem_1 
         Height          =   375
         Left            =   1080
         MaxLength       =   20
         TabIndex        =   1
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label Label3 
         Caption         =   "Item 3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Item 2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Item 1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   1455
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   6360
      Top             =   5160
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "FrmImpresionStikers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sql As String

Sub Buscar_Datos()

sql = "EXEC ACA_IMPRESION_MANTENIMIENTO 'V'"
Set GridEX1.ADORecordset = CargarRecordSetDesconectado(sql, cCONNECT)


End Sub

Private Sub Form_Load()

End Sub
