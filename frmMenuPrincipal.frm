VERSION 5.00
Begin VB.Form frmMenuPrincipal 
   Caption         =   "Acabados"
   ClientHeight    =   10380
   ClientLeft      =   2760
   ClientTop       =   2970
   ClientWidth     =   9600
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   10380
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command39 
      Caption         =   "Reporte de Incidencias Acabados"
      Height          =   495
      Left            =   6360
      TabIndex        =   38
      Top             =   8040
      Width           =   2835
   End
   Begin VB.CommandButton Command38 
      Caption         =   "Registro de Incidencias Acabado"
      Height          =   555
      Left            =   6360
      TabIndex        =   37
      Top             =   7380
      Width           =   2835
   End
   Begin VB.CommandButton Command37 
      Caption         =   "Command37"
      Height          =   735
      Left            =   6360
      TabIndex        =   36
      Top             =   6480
      Width           =   1935
   End
   Begin VB.CommandButton Command36 
      Caption         =   "Reporte Avance Encajado por Módulo y Fecha"
      Height          =   735
      Left            =   6240
      TabIndex        =   35
      Top             =   5640
      Width           =   2895
   End
   Begin VB.CommandButton Command35 
      Caption         =   "Command35"
      Height          =   735
      Left            =   6240
      TabIndex        =   34
      Top             =   4800
      Width           =   2895
   End
   Begin VB.CommandButton Command34 
      Caption         =   "Reporte Avance de Produccion Encajado"
      Height          =   810
      Left            =   6270
      TabIndex        =   33
      Top             =   3855
      Width           =   2835
   End
   Begin VB.CommandButton Command33 
      Caption         =   "Eficiencia Incentivo Semanal de Trabajadores - Transfer"
      Height          =   615
      Left            =   6120
      TabIndex        =   32
      Top             =   3120
      Width           =   3015
   End
   Begin VB.CommandButton Command32 
      Caption         =   "Reporte de  Transfer Reprocesos"
      Height          =   615
      Left            =   6120
      TabIndex        =   31
      Top             =   2520
      Width           =   3015
   End
   Begin VB.CommandButton Command31 
      Caption         =   "Reporte de  Transfer"
      Height          =   615
      Left            =   6120
      TabIndex        =   30
      Top             =   1920
      Width           =   3015
   End
   Begin VB.CommandButton Command30 
      Caption         =   "Reprocesos Transfer"
      Height          =   615
      Left            =   6120
      TabIndex        =   29
      Top             =   1320
      Width           =   3015
   End
   Begin VB.CommandButton Command29 
      Caption         =   "Transfer"
      Height          =   615
      Left            =   6120
      TabIndex        =   28
      Top             =   720
      Width           =   3015
   End
   Begin VB.CommandButton Command28 
      Caption         =   "Mantenimiento de Tipo de Proceso de Inspección"
      Height          =   615
      Left            =   6120
      TabIndex        =   27
      Top             =   120
      Width           =   3015
   End
   Begin VB.CommandButton Command27 
      Caption         =   "Producción Inspección por Calidad"
      Height          =   615
      Left            =   3120
      TabIndex        =   26
      Top             =   9840
      Width           =   3015
   End
   Begin VB.CommandButton Command26 
      Caption         =   "Eficiencia Incentivo Semanal de Trabajadores - Inspeccion"
      Height          =   615
      Left            =   3120
      TabIndex        =   25
      Top             =   9240
      Width           =   3015
   End
   Begin VB.CommandButton Command25 
      Caption         =   "Inspección Acabados Reprocesos"
      Height          =   615
      Left            =   120
      TabIndex        =   24
      Top             =   7920
      Width           =   3015
   End
   Begin VB.CommandButton Command23 
      Caption         =   "Producción Semanal de Inspección"
      Height          =   615
      Left            =   3120
      TabIndex        =   22
      Top             =   8520
      Width           =   3015
   End
   Begin VB.CommandButton Command22 
      Caption         =   "Inspección Acabados"
      Height          =   615
      Left            =   3120
      TabIndex        =   21
      Top             =   7920
      Width           =   3015
   End
   Begin VB.CommandButton Command21 
      Caption         =   "Reporte Minutos Estandar Empaque "
      Height          =   615
      Left            =   3120
      TabIndex        =   20
      Top             =   7320
      Width           =   3015
   End
   Begin VB.CommandButton Command20 
      Caption         =   "Reporte Caja Realizadas Pre Despacho"
      Height          =   615
      Left            =   3120
      TabIndex        =   19
      Top             =   6720
      Width           =   3015
   End
   Begin VB.CommandButton Command19 
      Caption         =   "Reporte Caja Pre Despacho"
      Height          =   615
      Left            =   3120
      TabIndex        =   18
      Top             =   6000
      Width           =   3015
   End
   Begin VB.CommandButton Command18 
      Caption         =   "Caja Pre Despacho"
      Height          =   615
      Left            =   3120
      TabIndex        =   17
      Top             =   5280
      Width           =   3015
   End
   Begin VB.CommandButton Command17 
      Caption         =   "Ingreso de prendas a Recuperado Segundas"
      Height          =   615
      Left            =   3120
      TabIndex        =   16
      Top             =   4560
      Width           =   3015
   End
   Begin VB.CommandButton Command16 
      Caption         =   "Registro de Operaciones , Tiempos y Avances  por Sector Manufactura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3120
      TabIndex        =   15
      Top             =   3840
      Width           =   3000
   End
   Begin VB.CommandButton Command15 
      Caption         =   "SEGUNDAS VS INGRESOS INSPECCION FINAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   14
      Top             =   3030
      Width           =   3000
   End
   Begin VB.CommandButton Command14 
      Caption         =   "STK ENACABADOS E INPSECCION FINAL ECN"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   13
      Top             =   2280
      Width           =   3000
   End
   Begin VB.CommandButton Command13 
      Caption         =   "CAJAS EN AUDITORIA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   12
      Top             =   1560
      Width           =   3000
   End
   Begin VB.CommandButton Command12 
      Caption         =   "CONSULTA Y EMISION STICKERS POR PRENDA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   11
      Top             =   810
      Width           =   3000
   End
   Begin VB.CommandButton Command11 
      Caption         =   "Composturas por Linea - Semana (Inspeccion Final) [ECN]"
      Height          =   705
      Left            =   3150
      TabIndex        =   10
      Top             =   60
      Width           =   3000
   End
   Begin VB.CommandButton Command10 
      Caption         =   "Avance Diario IFE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   9
      Top             =   5985
      Width           =   3000
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Saldos Muestras Protos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   8
      Top             =   3030
      Width           =   3000
   End
   Begin VB.CommandButton Command8 
      Caption         =   "Stock por confirmar recepcion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   7
      Top             =   2295
      Width           =   3000
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Packing Stock"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   6
      Top             =   1560
      Width           =   3000
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Imprime"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   5
      Top             =   5265
      Width           =   3000
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Embarques Saldos Prendas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   4
      Top             =   4530
      Width           =   3000
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Stock Almacen Pre Saldos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   3
      Top             =   810
      Width           =   3000
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Produccion Acabados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   2
      Top             =   3765
      Width           =   3000
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Salir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   1
      Top             =   6750
      Width           =   3000
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Stock Stanteria Acabados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   100
      TabIndex        =   0
      Top             =   75
      Width           =   3000
   End
   Begin VB.CommandButton Command24 
      Caption         =   "Producción Semanal de Inspección Reprocesos"
      Height          =   615
      Left            =   120
      TabIndex        =   23
      Top             =   8520
      Width           =   3015
   End
End
Attribute VB_Name = "frmMenuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    frmImprimirStockStanteriaAcabados.Show 1
End Sub


Private Sub Command10_Click()
frmAvanceDiarioIFEmpaq.Show 1
End Sub

Private Sub Command11_Click()
    frmComposturaPorLinea.Show 1
End Sub

Private Sub Command12_Click()
frmConsEmiStickerPrenda.Show 1
End Sub

Private Sub Command13_Click()
    frmIngresoCajaParaAuditoria.Show 1
End Sub

Private Sub Command14_Click()
    frmSTKenAcabadosEInsFinal.Show 1
End Sub

Private Sub Command15_Click()
    frmSegundasVsInspeccionFinal.Show 1
End Sub

Private Sub Command16_Click()
frmRegistroSector.Show 1
End Sub

Private Sub Command17_Click()
frm_IngPren_RecuSeg.Show 1
End Sub

Private Sub Command18_Click()
frmCajaPreDespacho.Show 1
End Sub

Private Sub Command19_Click()
FrmStockCajaPreDespacho.Show 1
End Sub

Private Sub Command2_Click()
frmProduccionAcabados.Show 1
End Sub

Private Sub Command20_Click()
FrmCajasRealizadasPreDespacho.Show 1
End Sub

Private Sub Command21_Click()
FrmEficienciaPersonalEmp.Show 1
End Sub

Private Sub Command22_Click()
frmInspeccionAcabados.Show 1
End Sub

Private Sub Command23_Click()
    FrmProd_Semanal_Inspeccion.Show 1
End Sub

Private Sub Command24_Click()
FrmProd_Semanal_Inspeccion_Reprocesos.Show 1
End Sub

Private Sub Command25_Click()
frmInspeccionAcabadosReprocesos.Show 1
End Sub

Private Sub Command26_Click()
FrmEfici_Incentivo_Inspecc.Show 1
End Sub

Private Sub Command27_Click()
''FrmProduccion_Inspeccion_Calidad.Show 1
FrmProduccion_Inspeccion_Reprocesos_Calidad.Show 1
End Sub

Private Sub Command28_Click()
FrmMante_TipoInspe.Show 1
End Sub

Private Sub Command29_Click()
    frmTransferAcabados.Show 1
End Sub

Private Sub Command3_Click()
frmStockAlmacenPreSaldos.Show 1
End Sub

Private Sub Command30_Click()
    FrmTransferAcabados_Repro.Show 1
End Sub

Private Sub Command31_Click()
    FrmProduccion_Transfer_Calidad.Show 1
End Sub

Private Sub Command32_Click()
    FrmProduccion_Transfer_Reprocesos_Calidad.Show 1
End Sub

Private Sub Command33_Click()
FrmEfici_Incentivo_Transfer.Show 1
End Sub

Private Sub Command34_Click()
Frm_RepAvanceEncajadoxLinea.Show 1
End Sub

Private Sub Command36_Click()
    frmRptControlAvanceEncajado.Show 1
End Sub

Private Sub Command37_Click()
FrmImpresionStikers.Show 1
End Sub

Private Sub Command38_Click()
frmMantIncidenciaAcabado.Show 1
End Sub

Private Sub Command39_Click()
frmReporteIncidenciasAcabados.Show 1
End Sub

Private Sub Command4_Click()
frmEmbSaldoPrendas.Show 1
End Sub

Private Sub Command5_Click()
Unload Me
End Sub

Private Sub Command6_Click()
frmImprime.Show 1
End Sub

Private Sub Command7_Click()
frmPackingStock.Show 1
End Sub

Private Sub Command8_Click()
frmStockConfirmarRecepcion.Show 1
End Sub

Private Sub Command9_Click()
    frmSaldosMuestrasProtos.Show 1
End Sub

Private Sub Form_Load()

    cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=precotex_textil;Data Source=192.168.1.9"
    cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=SERVERDATA"
    
'cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD;Data Source=HIALPESA4"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=TEMPO;Data Source=HIALPESA3"

'cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=SEGURIDAD_DESARROLLO;Data Source=CESAR_SERVIDOR"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=HIALPESA;Data Source=HIALPESA4"
'cCONNECT = "Provider=sqloledb;Server=hialpesa4;Database=hialpesa;Integrated Security=SSPI;"

'cSEGURIDAD = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=Seguridad_DESARROLLO;Data Source=cotton_bel"
'cCONNECT = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=DESARROLLO;Data Source=cotton_bel"

vusu = "SISTEMAS"
vemp1 = "0001"
vemp = "07"
'vemp = "01"
vper = "0001"
vRuta = App.Path '"C:\Desarrollo\HIALPESA\Estilo_Propio"
End Sub
