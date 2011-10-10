VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSComm32.ocx"
Begin VB.Form frmAdiccionaCaja 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Adicciona Caja"
   ClientHeight    =   6555
   ClientLeft      =   4950
   ClientTop       =   870
   ClientWidth     =   5595
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   5595
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSCommLib.MSComm MSComm 
      Left            =   4680
      Top             =   5880
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin VB.Frame FrmIncompletas 
      Caption         =   "Detalle de Caja Incompleta"
      Height          =   4935
      Left            =   5760
      TabIndex        =   34
      Top             =   120
      Width           =   6375
      Begin VB.CommandButton CmdGrabarTalla 
         Caption         =   "Grabar Tallas"
         Height          =   495
         Left            =   2280
         TabIndex        =   36
         Top             =   4320
         Width           =   1815
      End
      Begin GridEX20.GridEX GridTalla 
         Height          =   3915
         Left            =   120
         TabIndex        =   35
         Top             =   240
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   6906
         Version         =   "2.0"
         AutomaticSort   =   -1  'True
         RecordNavigator =   -1  'True
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         GridLineStyle   =   2
         HideSelection   =   2
         MethodHoldFields=   -1  'True
         GroupByBoxInfoText=   "Arrastra la cabecera de una columna aquí para agruparlo por esa misma columna"
         GroupByBoxVisible=   0   'False
         ImageCount      =   1
         ImagePicture1   =   "frmAdiccionaCaja.frx":0000
         HeaderFontName  =   "Verdana"
         HeaderFontBold  =   -1  'True
         HeaderFontSize  =   6.75
         HeaderFontWeight=   700
         FontName        =   "Tahoma"
         ColumnHeaderHeight=   270
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmAdiccionaCaja.frx":01DA
         Column(2)       =   "frmAdiccionaCaja.frx":02A2
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmAdiccionaCaja.frx":0346
         FormatStyle(2)  =   "frmAdiccionaCaja.frx":046E
         FormatStyle(3)  =   "frmAdiccionaCaja.frx":051E
         FormatStyle(4)  =   "frmAdiccionaCaja.frx":05D2
         FormatStyle(5)  =   "frmAdiccionaCaja.frx":06AA
         FormatStyle(6)  =   "frmAdiccionaCaja.frx":0762
         ImageCount      =   1
         ImagePicture(1) =   "frmAdiccionaCaja.frx":0842
         PrinterProperties=   "frmAdiccionaCaja.frx":0A1C
      End
   End
   Begin VB.Frame Frame1 
      Height          =   6135
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5415
      Begin VB.TextBox Txt_PesoManual 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00;(0.00)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   1
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   2880
         TabIndex        =   37
         Text            =   "00.000"
         Top             =   3240
         Width           =   960
      End
      Begin VB.CheckBox chkinmovilizar 
         Caption         =   "Congelar Datos"
         Height          =   285
         Left            =   3360
         TabIndex        =   33
         Top             =   4680
         Visible         =   0   'False
         Width           =   1530
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Banner"
         Height          =   375
         Index           =   1
         Left            =   2640
         TabIndex        =   30
         Top             =   120
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.OptionButton OptCliente 
         Caption         =   "Otros Clientes"
         Height          =   375
         Index           =   0
         Left            =   600
         TabIndex        =   29
         Top             =   120
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Frame Frame2 
         Height          =   975
         Left            =   240
         TabIndex        =   23
         Top             =   4920
         Visible         =   0   'False
         Width           =   5055
         Begin VB.TextBox TxtNum_Movstk 
            Height          =   315
            Left            =   1020
            TabIndex        =   28
            Top             =   570
            Width           =   1635
         End
         Begin VB.Label Label11 
            Caption         =   "Movimiento"
            Height          =   195
            Left            =   90
            TabIndex        =   27
            Top             =   630
            Width           =   885
         End
         Begin VB.Label LblNom_Almacen 
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1620
            TabIndex        =   26
            Top             =   210
            Width           =   3375
         End
         Begin VB.Label LblCod_Almacen 
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   1020
            TabIndex        =   25
            Top             =   210
            Width           =   585
         End
         Begin VB.Label Label8 
            Caption         =   "Almacen"
            Height          =   195
            Left            =   90
            TabIndex        =   24
            Top             =   240
            Width           =   645
         End
      End
      Begin VB.CheckBox chkRetenidoAcabado 
         Caption         =   "Retenido por caja incompleta"
         Height          =   285
         Left            =   240
         TabIndex        =   14
         Top             =   4680
         Width           =   3015
      End
      Begin VB.TextBox TxtTalla 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1800
         TabIndex        =   13
         Top             =   1710
         Width           =   3375
      End
      Begin VB.TextBox TxtdesPresent 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1800
         TabIndex        =   12
         Top             =   1350
         Width           =   3375
      End
      Begin VB.TextBox txtDes_estpro 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   2595
         TabIndex        =   11
         Top             =   990
         Width           =   2625
      End
      Begin VB.TextBox txtCod_Ordpro 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1815
         TabIndex        =   10
         Top             =   990
         Width           =   795
      End
      Begin VB.TextBox TxtCod_Dimension 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1800
         TabIndex        =   9
         Top             =   2550
         Width           =   675
      End
      Begin VB.TextBox TxtDes_Dimension 
         BackColor       =   &H80000013&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2520
         TabIndex        =   8
         Top             =   2550
         Width           =   2685
      End
      Begin VB.TextBox txtPesoNeto 
         Enabled         =   0   'False
         Height          =   285
         Left            =   1800
         TabIndex        =   7
         Text            =   "0"
         Top             =   3840
         Width           =   840
      End
      Begin VB.TextBox txtPesoBruto 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   10250
            SubFormatType   =   1
         EndProperty
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1800
         TabIndex        =   6
         Text            =   "00.000"
         Top             =   3255
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.CommandButton cmdBuscaOperario 
         Caption         =   "Peso Bruto"
         Height          =   330
         Left            =   3120
         TabIndex        =   5
         Top             =   2880
         Visible         =   0   'False
         Width           =   1410
      End
      Begin VB.TextBox txtCod_Modulo 
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Top             =   2085
         Width           =   840
      End
      Begin VB.TextBox txtNombre_Modulo 
         Height          =   285
         Left            =   2760
         TabIndex        =   3
         Top             =   2100
         Width           =   2490
      End
      Begin VB.TextBox txtCodBarra 
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Top             =   585
         Width           =   3375
      End
      Begin VB.Image Image1 
         Height          =   1395
         Left            =   3120
         Picture         =   "frmAdiccionaCaja.frx":0BF4
         Top             =   2880
         Width           =   1980
      End
      Begin VB.Label lblPeso_Caja 
         BorderStyle     =   1  'Fixed Single
         Height          =   225
         Left            =   1800
         TabIndex        =   32
         Top             =   2895
         Width           =   810
      End
      Begin VB.Label Label9 
         Caption         =   "Peso Caja"
         Height          =   225
         Left            =   360
         TabIndex        =   31
         Top             =   2940
         Width           =   1080
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Talla"
         Height          =   195
         Left            =   360
         TabIndex        =   22
         Top             =   1815
         Width           =   345
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Presentacion"
         Height          =   195
         Left            =   360
         TabIndex        =   21
         Top             =   1455
         Width           =   930
      End
      Begin VB.Label lblOrdPro 
         AutoSize        =   -1  'True
         Caption         =   "NP :"
         Height          =   195
         Left            =   360
         TabIndex        =   20
         Top             =   1020
         Width           =   315
      End
      Begin VB.Label Label7 
         Caption         =   "Dimension Caja"
         Height          =   225
         Left            =   360
         TabIndex        =   19
         Top             =   2595
         Width           =   1275
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Peso Neto"
         Height          =   195
         Left            =   360
         TabIndex        =   18
         Top             =   3960
         Width           =   750
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Peso Bruto"
         Height          =   195
         Left            =   375
         TabIndex        =   17
         Top             =   3360
         Width           =   780
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Módulo"
         Height          =   195
         Left            =   360
         TabIndex        =   16
         Top             =   2190
         Width           =   525
      End
      Begin VB.Label Label1 
         Caption         =   "Nro de Caja"
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   630
         Width           =   1455
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   1
      Top             =   5760
      Visible         =   0   'False
      Width           =   2460
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmAdiccionaCaja.frx":402A
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmAdiccionaCaja"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Nosalir As Boolean, sCliente_Banner As String, sPOs As String, Tipo_Embarque As String

Dim Barras_Cliente As String, Barras_Propio As String, sTipo_Embar As String, sPO_Embar As String

Public codBarra As String
Public Codigo As String
Public Descripcion As String
Public STRsql As String
Public fecRealizacion As String
Dim Reg As ADODB.Recordset
Public sFlg_Captura As String
'================================================================================================================================
' DATOS DE BALANZA
'================================================================================================================================
Const APPLICATION As String = "CONFIG" 'CONSTANTE QUE HACE REFERENCIA AL ENCABEZADO DEL ARCHIVO DE CONFIGURACION
Dim Cod_Balanza As String     ' codigo de la Balanza que obtenemos del archivo de configuracion.
Dim minuto As Integer
Dim inbuffer As String
Dim cadena As String
Dim Auxcadena As String       ' Variable que contiene un temporal del peso de la balanza
Dim bandera As Boolean        ' Esta variable me permitira solo grabar el peso cuando este estable y sea distinto su valor
                              ' al anterior peso
                             
Private Type Valores           ' Tipo de Datos que nos indica los valores que usara el algoritmo para caprurar el Peso de La Balanza
   N_Caract_Cadena As Integer ' Cantidad de Caracteres que tiene la cadena es enviada de la Balanza a la PC
   Pos_Inicio As Integer      ' Posicion Inicial de donde se leerá el Peso de la Balanza
   N_Caracteres As Integer    ' Cantidad de Caracteres que contienen el valor del Peso de la Balanza
End Type

Private ValoresAlgoritmo As Valores
'**************************
'Variables para capturar los Puertos com configurados
Private obj_cQueryReg As New cQueryReg      ' objeto de referencia a la clase
' ruta del registro donde buscar los puetos COM
Private Const RUTAREGISTRO As String = "HKEY_LOCAL_MACHINE\HARDWARE\DEVICEMAP\SERIALCOMM"
Private valores_clave() As String             ' arreglo que guardara los datos de la carpeta de registro
'Public strSQL As String
Public PuertosCom As String

Dim Path_Archivo_Ini As String 'Path del Archivo_Ini
'***********************************************************************************************************'
' FUNCIONES PARA PODER CREAR ARCHIVOS *.INI
'***********************************************************************************************************'
'--> INICIO
'Función api que recupera un valor-dato de un archivo Ini
Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
    ByVal lpApplicationName As String, _
    ByVal lpKeyName As String, _
    ByVal lpDefault As String, _
    ByVal lpReturnedString As String, _
    ByVal nSize As Long, _
    ByVal lpFileName As String) As Long

'Función api que Escribe un valor - dato en un archivo Ini
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" ( _
    ByVal lpApplicationName As String, _
    ByVal lpKeyName As String, _
    ByVal lpString As String, _
    ByVal lpFileName As String) As Long

'================================================================================================================================
' FIN
'================================================================================================================================

Private Sub chkinmovilizar_Click()
If chkinmovilizar.Value = 1 Then 'habilitado
    txtCod_Modulo.Enabled = False
    txtNombre_Modulo.Enabled = False
    TxtCod_Dimension.Enabled = False
    TxtDes_Dimension.Enabled = False
    txtPesoBruto.Enabled = False
    txtPesoNeto.Enabled = False
    cmdBuscaOperario.Enabled = False
    OptCliente(0).Enabled = False
    OptCliente(1).Enabled = False
Else                               'Deshabilitado
    txtCod_Modulo.Enabled = True
    txtNombre_Modulo.Enabled = True
    TxtCod_Dimension.Enabled = True
    TxtDes_Dimension.Enabled = True
    txtPesoBruto.Enabled = True
    txtPesoNeto.Enabled = True
    cmdBuscaOperario.Enabled = True
    OptCliente(0).Enabled = True
    OptCliente(1).Enabled = True

End If
txtCodBarra.SetFocus
End Sub

Private Sub chkRetenidoAcabado_Click()
                                        
txtCodBarra.SetFocus
'If chkRetenidoAcabado.Value = 0 Then
'    width = 5805
'
'Else
'    width = 12465
'End If
End Sub



Private Sub cmdBuscaPesos()
On Error GoTo FALLO
'-----------------------------
'cmdConectar.Enabled = False
'cmdDesconectar.Enabled = True
'LblVisor.Visible = True
'ShpEstable.Visible = True
'LblKilos.Visible = True
'-----------------------------
If (MSComm.PortOpen = True) Then
            MSComm.PortOpen = False
End If
'************ Buscamos lo configuracion en la BD ****************
'                      B001 =Balanza de Embalado


Cod_Balanza = "OH01"
STRsql = "EXEC CF_Devuelve_Datos_Balanza_Precotex '" & Cod_Balanza & "'"



Set Reg = CargarRecordSetDesconectado(STRsql, cCONNECT)
If Reg.RecordCount > 0 Then
    Me.Caption = "Captura Peso de la " & Reg!Nombre
Else
   MsgBox "Los valores de la balanza no se pueden obtener." & vbCrLf & _
   "Por favor comuniquese con el Area de Soporte Técnico", vbInformation, "EL SISTEMA AVISA"
   Exit Sub
End If

'****************************************************************
With MSComm
        .CommPort = Reg!PuertoCom
        .RThreshold = 1
        '.Settings = 9600, n,8,1"
        .Settings = Reg!Baudios & "," & Reg!Paridad & "," & Reg!BitDatos & "," & Reg!BitParada
        .PortOpen = True
End With
Exit Sub
FALLO:
'If Err.Description <> "Numero de Puerto no valido" Then MsgBox Err.Source & vbCrLf & Err.Description, vbInformation, "EL SISTEMA AVISA"
If Err.Description = "Número de puerto no válido" Then
   MsgBox "El Puerto de la Balanza no esta configurado " & vbCrLf & _
   "Por favor comuniquese con el Area de Soporte Técnico", vbInformation, "EL SISTEMA AVISA"
Else
    MsgBox Err.Source & vbCrLf & Err.Description, vbInformation, "EL SISTEMA AVISA"
End If
End Sub

Private Sub CmdGrabarTalla_Click()
Call GrabarDatosTalla
End Sub
Private Sub GrabarDatosTalla()

On Error GoTo ERRX:

Dim var As String
Dim rs As ADODB.Recordset, rsMotivos As ADODB.Recordset
Dim id As String
If MsgBox("Desea Grabar la informacion Ingresada ", vbQuestion + vbYesNo, "Pregunta") = vbYes Then

'****************** RECORREMOS LA GRILLA PARA GUARDAR LA INFORMACION ***********************************


Dim i As Integer, j As Integer, secuencia As Integer
secuencia = 0
Dim sRows As Integer, sRowsMotivos As Integer
    sRows = Reg.RecordCount
        
    Reg.MoveFirst
    
    With Reg
        For i = 1 To sRows
            
                        STRsql = "EXEC Sp_ActualizaCajaIncompleta '" & Trim(Reg!Num_Caja) & "','" & _
                        Trim((Reg!cod_cliente)) & "','" & _
                        Trim((Reg!COD_PURORD)) & "','" & _
                        Trim((Reg!Cod_LotPurOrd)) & "','" & _
                        Trim((Reg!cod_estcli)) & "','" & _
                        Trim((Reg!Cod_ColCli)) & "','" & _
                        Trim((Reg!Talla)) & "'," & Reg!Num_PrendasReales & " "
                
                        Call ExecuteSQL(cCONNECT, STRsql)
             
                        Reg.MoveNext
        Next
    End With
    Screen.MousePointer = VBRUN.MousePointerConstants.vbDefault
    MsgBox "La Informacion ha sido Actualizada Satisfactoriamente", vbInformation, "AVISO"
 End If

Exit Sub
ERRX:
    MsgBox Err.Description, vbCritical + vbOKOnly, "GrabarDatos"
End Sub
Private Sub Form_Load()

'OptCliente.Value = True

Nosalir = False
txtNombre_Modulo = txtNombre_Modulo

If sFlg_Captura = "M" Then

        '''MODULO_EXTERNO
         If (MSComm.PortOpen = True) Then
                MSComm.PortOpen = False
         End If
         bandera = True
        ' Call ConfiguraCadenaConexion
         'Path del fichero Ini
         Path_Archivo_Ini = App.Path & "\config.ini"
         'Lee el codigo de la Balanza que esta en el archivo INI
         Cod_Balanza = Leer_Ini(Path_Archivo_Ini, "BALANZA", 0)
         'minuto = 0
         Call ConfiguraValoresAlgoritmo
        Call cmdBuscaPesos
        
        
End If

If sFlg_Captura = "M" Then
    Txt_PesoManual.Enabled = True
End If

txtPesoBruto.Visible = True
Txt_PesoManual.Visible = False
txtPesoBruto.Enabled = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
        codBarra = ""
    End If
End Sub



Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
'Select Case ActionName
'    Case "ACEPTAR"
'        Salvar_Datos
'        If Not Nosalir Then Unload Me
'    Case "CANCELAR"
'        Me.codBarra = ""
'        Unload Me
'End Select
End Sub

Private Sub GridTalla_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
Select Case ColIndex
        Case Is = GridTalla.Columns("NUM_CAJA").Index
           Cancel = True
        Case Is = GridTalla.Columns("TALLA").Index
           Cancel = True
        Case Is = GridTalla.Columns("NUM_PRENDASEGUNCLIENTE").Index
           Cancel = True
        Case Else
           Cancel = False
        End Select
End Sub

Private Sub GridTalla_RowFormat(RowBuffer As GridEX20.JSRowData)
 If GridTalla.RowCount = 0 Then Exit Sub
    
    Dim CantidadCalidad0 As JSFmtCondition

    Set CantidadCalidad0 = GridTalla.FmtConditions.Add(GridTalla.Columns("Num_PrendasReales").Index, jgexEqual, "0")
    
    With CantidadCalidad0.FormatStyle
        .ForeColor = RGB(0, 0, 0)
        .FontSize = 8
        .BackColor = RGB(255, 255, 255)
        '.FontBold = True
    End With
   

    'Dim MostrarCantidadCalificados As JSFmtCondition '  Muestra en el grupo la cantidad de Calificados

    'Set MostrarCantidadCalificados = GridTalla.FmtConditions.Add(GridTalla.Columns("Calidad").Index, jgexNotEqual, "0")

    'With GridTalla.FmtConditions
    '        .ApplyGroupCondition = True
    '        .ShowGroupConditionCount = True
            '.GroupConditionCountTitle = "Rollos Calificados "
            'Set MostrarCantidadCalificados = .GroupCondition
    'End With
    'MostrarCantidadCalificados.SetCondition GridRollos.Columns("Calidad").Index, jgexNotEqual, "0"
    'MostrarCantidadCalificados.FormatStyle.FontBold = True
End Sub

Private Sub OptCliente_Click(Index As Integer)
txtCodBarra.SetFocus
End Sub

Private Sub Txt_PesoManual_KeyPress(KeyAscii As Integer)
    If KeyAscii <> 13 Then
        Call SoloNumeros(Txt_PesoManual, KeyAscii, True, 3, 3)

    End If
End Sub



Private Sub TxtCod_Dimension_GotFocus()
    SelectionText txtPesoBruto
End Sub

Private Sub TxtCod_Dimension_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        If Trim(TxtCod_Dimension.Text) = "" Then
            BUSCA_DIMENSION (3)
        Else
            BUSCA_DIMENSION (1)
        End If
    End If
End Sub

Private Sub txtCod_Modulo_GotFocus()
    SelectionText TxtCod_Dimension
End Sub

Private Sub txtCodBarra_GotFocus()
If txtCod_Modulo.Enabled = True Then
    SelectionText txtCod_Modulo
End If
End Sub

Private Sub TxtCodBarra_KeyPress(KeyAscii As Integer)

On Error GoTo Guardar

  Dim rs As New ADODB.Recordset, rv As New ADODB.Recordset
  Dim lCod_BarraBanner As Long, lCod_CajaPropio As Long
  Dim strSQL2 As String
  



If KeyAscii = 13 Then

    
        If Trim(txtCod_Modulo.Text) = "" Or Trim(txtNombre_Modulo.Text) = "" Then
            MsgBox "Debe ingresar el modulo", vbCritical, "Error"
            txtCodBarra.Text = ""
            txtCod_Modulo.SetFocus
            Exit Sub
        End If
        
        If sFlg_Captura = "A" Then
            If (Trim(txtPesoBruto.Text) = 0 Or Trim(txtPesoBruto.Text) = "") And chkRetenidoAcabado.Value = 0 Then
            
                If Len(Trim(txtCodBarra.Text)) >= 10 Then
                
                    Barras_Cliente = Mid(txtCodBarra.Text, 14, 6)
                                           
                    lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja_Cliente=" & Barras_Cliente & "", cCONNECT)
                       
                     If lCod_CajaPropio = 0 Then
                            MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                            Exit Sub
                     ElseIf IsNull(lCod_CajaPropio) Then
                            MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                            Exit Sub
                     End If
                          
                    If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(lCod_CajaPropio) & "", cCONNECT) = "00005" Then
                        Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '00005','" & Trim(lCod_CajaPropio) & "'")
                        If Not rv Is Nothing Then
                          If rv.RecordCount = 1 Then
                            rv.MoveFirst
                            Me.txtPesoNeto.Text = rv!Total
                          End If
                        End If
                     
                     Set rv = Nothing
                    End If
            
                Else
                        
                        Dim sClientes As String
                        
                        sClientes = DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(txtCodBarra.Text) & "", cCONNECT)
                        sPO_Embar = DevuelveCampo("select Cod_PurOrd from cf_cajadespacho where Num_Caja=" & Trim(txtCodBarra.Text) & "", cCONNECT)
                        
                        sTipo_Embar = "select isnull(Cod_Embarque,'') from TG_PURORD where  Cod_Cliente='" & Trim(sClientes) & "' AND Cod_PurOrd='" & Trim(sPO_Embar) & "'"
                        
                        
                        If DevuelveCampo(sTipo_Embar, cCONNECT) = "" Then
                            MsgBox "No se puede registrar el peso porque comercial no ingreso el tipo de embarque...", vbCritical, "Error"
                            Exit Sub
                        End If
                        
                        If sClientes = "" Then
                             MsgBox "La caja ingresada no existe...", vbCritical, "Error"
                            Exit Sub
                        End If
                        
                        'Se desactiva, ahora todo debe de pesarse. 16/082019 MK
                        ' If DevuelveCampo(sTipo_Embar, cCONNECT) = "AIR" Then
                            If txtPesoNeto.Text = 0 Then
                                MsgBox "El envio de esta caja se realizara de forma area por lo tanto se tiene que pesar en la balanza...", vbCritical, "Error"
                                Exit Sub
                            End If
                        ' End If
                        
                        
                
'                        If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(TxtCodBarra.Text) & "", cCONNECT) = "00005" Then
''''''''''''                        If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(txtCodBarra.Text) & "", cCONNECT) = sClientes Then
'''''''''''''                            Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '00005','" & Trim(TxtCodBarra.Text) & "'")
''''''''''''
''''''''''''
''''''''''''                            Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '" & Trim(sClientes) & "','" & Trim(txtCodBarra.Text) & "'")
''''''''''''                             If Not rv Is Nothing Then
''''''''''''                               If rv.RecordCount = 1 Then
''''''''''''                                 rv.MoveFirst
''''''''''''                                 Me.txtPesoNeto.Text = rv!Total
''''''''''''                               End If
''''''''''''                             End If
''''''''''''
''''''''''''                             Set rv = Nothing
''''''''''''
''''''''''''                        Else
''''''''''''
''''''''''''                            MsgBox "Debe ingresar el peso bruto de la caja", vbCritical, "Error"
''''''''''''                            txtCodBarra.Text = ""
''''''''''''            '                txtPesoBruto.SetFocus
''''''''''''                            Exit Sub
''''''''''''                        End If
                        
               End If
                        
            End If
        End If
        
        If sFlg_Captura = "M" Then
        
            If Len(Trim(txtCodBarra.Text)) >= 10 Then
                
                    Barras_Cliente = Mid(txtCodBarra.Text, 14, 6)
                                           
                    lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja_Cliente=" & Barras_Cliente & "", cCONNECT)
                       
                     If lCod_CajaPropio = 0 Then
                            MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                            Exit Sub
                     ElseIf IsNull(lCod_CajaPropio) Then
                            MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                            Exit Sub
                     End If
                     
                    If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(lCod_CajaPropio) & "", cCONNECT) = "00005" Then
                        Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '00005','" & Trim(lCod_CajaPropio) & "'")
                        If Not rv Is Nothing Then
                          If rv.RecordCount = 1 Then
                            rv.MoveFirst
                            Me.txtPesoNeto.Text = rv!Total
                          End If
                        End If
                     
                     Set rv = Nothing
                    End If
                     
            Else
                        
                        Dim sClientes2 As String
                                    
                        sClientes2 = DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(txtCodBarra.Text) & "", cCONNECT)
                    
                        If (Trim(Txt_PesoManual.Text) = 0 Or Trim(Txt_PesoManual.Text) = "") And chkRetenidoAcabado.Value = 0 Then
                            
                            'If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(txtCodBarra.Text) & "", cCONNECT) = "00005" Then--edita por carlos v 170819
            '                           Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '00005','" & Trim(txtCodBarra.Text) & "'")   --edita por carlos v 170819
                                        'Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '" & Trim(sClientes) & "','" & Trim(txtCodBarra.Text) & "'")--edita por carlos v 170819
''''''''''                                        Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '" & Trim(sClientes2) & "','" & Trim(txtCodBarra.Text) & "'")
''''''''''
''''''''''                                        If Not rv Is Nothing Then
''''''''''                                          If rv.RecordCount = 1 Then
''''''''''                                            rv.MoveFirst
''''''''''                                            Me.txtPesoNeto.Text = rv!Total
''''''''''                                          End If
''''''''''                                        End If
''''''''''
''''''''''                                        Set rv = Nothing
                               
            '                Else--edita por carlos v 170819
            '                    MsgBox "Debe ingresar el peso bruto de la caja", vbCritical, "Error"--edita por carlos v 170819
            '                    txtCodBarra.Text = ""--edita por carlos v 170819
            '                    Txt_PesoManual.SetFocus--edita por carlos v 170819
            '                    Exit Sub--edita por carlos v 170819
            '                End If--edita por carlos v 170819
                            
                        End If
            End If
        End If
        
        
        If chkRetenidoAcabado.Value = 1 Then
            txtPesoBruto.Text = 0
        End If
        
    
                    Dim sCod_Barras_Cadena As Long, sCod_Barras_Entero As Long
                    
                    If Len(Trim(txtCodBarra.Text)) >= 10 Then

                        Barras_Cliente = Mid(txtCodBarra.Text, 14, 6)
                        
                         lCod_CajaPropio = DevuelveCampo("select num_caja from cf_cajadespacho where Num_Caja_Cliente=" & Barras_Cliente & "", cCONNECT)
                            
                          If lCod_CajaPropio = 0 Then
                                 MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                                 Exit Sub
                          ElseIf IsNull(lCod_CajaPropio) Then
                                 MsgBox "Código de barras incorrecto o no existe para el Cliente Banner, favor de verificar..", vbCritical, "Error"
                                 Exit Sub
                          End If
                          
                          
                            If DevuelveCampo("select Cod_Cliente from cf_cajadespacho where Num_Caja=" & Trim(lCod_CajaPropio) & "", cCONNECT) = "00005" Then
                                Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '00005','" & Trim(lCod_CajaPropio) & "'")
                                If Not rv Is Nothing Then
                                  If rv.RecordCount = 1 Then
                                    rv.MoveFirst
                                    Me.txtPesoNeto.Text = rv!Total
                                  End If
                                End If
                             
                             Set rv = Nothing
                            End If
                        
            
                    Else
                        lCod_CajaPropio = txtCodBarra.Text
                    End If

    
        Set rs = GetDataSet(cCONNECT, "AC_CONSULTA_NP_CAJA '" & lCod_CajaPropio & "'")
        If Not rs Is Nothing Then
            If rs.RecordCount = 1 Then
                rs.MoveFirst
                Me.txtCod_Ordpro = rs!cod_ordpro
                Me.txtDes_estpro = rs!DES_ESTPRO
                Me.TxtdesPresent = rs!Present
                Me.TxtTalla = rs!Talla
                Me.TxtCod_Dimension = rs!COD_DIMENSION_CAJA
                Me.TxtDes_Dimension = rs!DES_DIMENSIONCAJA
                sCliente_Banner = rs!cod_cliente
                sPOs = rs!COD_PURORD
                
                lblPeso_Caja.Caption = "0.00"
                lblPeso_Caja.Caption = DevuelveCampo("SELECT Peso_Caja_Vacia FROM CF_DimensionCaja WHERE Cod_DimensionCaja='" & Trim(TxtCod_Dimension.Text) & "'", cCONNECT)
                
                   
    
'                Tipo_Embarque = "select Cod_Embarque from TG_PURORD where  Cod_Cliente='00005' AND Cod_PurOrd='" & Trim(sPOs) & "'"
                Tipo_Embarque = "select Cod_Embarque from TG_PURORD where  Cod_Cliente='" & Trim(sCliente_Banner) & "' AND Cod_PurOrd='" & Trim(sPOs) & "'"
                
                
                If DevuelveCampo(Tipo_Embarque, cCONNECT) = "" Then
                    MsgBox "No se puede registrar el peso porque comercial no ingreso el tipo de embarque...", vbCritical, "Error"
                    Exit Sub
                End If
    
                
'                If sCliente_Banner = "00005" And DevuelveCampo(Tipo_Embarque, cCONNECT) <> "AIR" Then
''''''''''                If DevuelveCampo(Tipo_Embarque, cCONNECT) <> "AIR" Then
''''''''''                    If sFlg_Captura = "A" Then
''''''''''
''''''''''
''''''''''                            If Trim(sCliente_Banner) <> "00005" Then
''''''''''
''''''''''                                Set rv = GetDataSet(cCONNECT, "ACA_CALCULA_PESO_DESPACHO_BANNER '" & Trim(sCliente_Banner) & "','" & Trim(txtCodBarra.Text) & "'")
''''''''''                                If Not rv Is Nothing Then
''''''''''                                  If rv.RecordCount = 1 Then
''''''''''                                    rv.MoveFirst
''''''''''                                    Me.txtPesoNeto.Text = rv!Total
''''''''''                                  End If
''''''''''                                End If
''''''''''
''''''''''                                Set rv = Nothing
''''''''''                            End If
''''''''''
''''''''''                            If Me.txtPesoNeto.Text = 0 Then
''''''''''                                MsgBox "Aun no se ingreso el peso previamente para realizar la lectura automatica...", vbCritical, "Error"
''''''''''                                Exit Sub
''''''''''                            End If
''''''''''
''''''''''
''''''''''                            txtPesoBruto.Text = CDbl(txtPesoNeto.Text) + CDbl(lblPeso_Caja.Caption)
''''''''''
''''''''''
''''''''''                   Else
''''''''''                        Me.Txt_PesoManual.Text = CDbl(txtPesoNeto.Text) + CDbl(lblPeso_Caja.Caption)
''''''''''                   End If
''''''''''                Else
                     If CDbl(txtPesoBruto.Text) < 0 Or CDbl(txtPesoBruto.Text) = 0 Then
                        MsgBox "El tipo de Envio es Aéreo, tiene que colocar la caja en la balanza...", vbCritical, "Error"
                        Exit Sub
                     End If
                
                    txtPesoNeto.Text = CDbl(txtPesoBruto.Text) - CDbl(lblPeso_Caja.Caption)
''''''''''                End If
'                txtPesoNeto.Text = CDbl(txtPesoBruto.Text) - CDbl(lblPeso_Caja.Caption)
                
                If Me.chkRetenidoAcabado.Value = 0 Then
                
                    SALVAR_DATOS (lCod_CajaPropio)
                    
                    txtCodBarra.Text = ""
                    txtCodBarra.SetFocus
                    'Unload Me
                    
                Else
                    'Call MUESTRA_DETALLE_TALLAS(lCod_CajaPropio)
                        strSQL2 = "EXEC Sp_ActualizaCajaIncompleta '" & lCod_CajaPropio & "','" & Trim(txtCod_Modulo.Text) & "'"
                        Call ExecuteSQL(cCONNECT, strSQL2)
                        
                        txtCodBarra.Text = ""
                        txtCodBarra.SetFocus
                End If

            End If
        End If
        
    End If
    Set rs = Nothing
    
Exit Sub

Guardar:
MsgBox "Ocurrio un Error al Guardar" & Space(5) & Err.Description, vbCritical, "Guardar"
End Sub

Private Sub TxtDes_Dimension_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(TxtDes_Dimension.Text) = "" Then
            BUSCA_DIMENSION (3)
        Else
            BUSCA_DIMENSION (2)
        End If
    End If
End Sub

Private Sub txtCod_modulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(Me.txtCod_Modulo.Text) = "" Then
            Call Me.BuscaModulo(3)
        Else
            Call Me.BuscaModulo(1)
        End If
        MODULO_EXTERNO
    End If

End Sub

Public Sub MODULO_EXTERNO()
    If DevuelveCampo("SELECT DBO.CF_MUESTRA_FLAG_MODULO_EXTERNO('" & txtCod_Modulo.Text & "')", cCONNECT) = "S" Then
        Frame2.Visible = True
        LblCod_Almacen.Caption = DevuelveCampo("SELECT COD_ALMACEN FROM CF_ALMACEN WHERE Flg_PostCostura='*'", cCONNECT)
        LblNom_Almacen.Caption = DevuelveCampo("SELECT NOM_ALMACEN FROM CF_ALMACEN WHERE Flg_PostCostura='*'", cCONNECT)
    Else
        LblCod_Almacen.Caption = ""
        LblNom_Almacen.Caption = ""
        TxtNum_Movstk.Text = ""
        Frame2.Visible = False
    End If
End Sub

Private Sub txtNombre_Modulo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
      If Trim(txtNombre_Modulo.Text) = "" Then
        Call Me.BuscaModulo(3)
      Else
         Call Me.BuscaModulo(2)
      End If
    End If
   
End Sub


Public Sub BuscaModulo(opcion As Integer)
Dim sField As String, iRows As Long
Dim rstAux As ADODB.Recordset
    
    STRsql = " SELECT RTRIM(Cod_Modulo) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM AC_MODULOS_PRODUCCION WHERE "
    txtCod_Modulo = Trim(txtCod_Modulo)
    txtNombre_Modulo = Trim(txtNombre_Modulo)
    sField = txtCod_Modulo
    Select Case opcion
    Case 1: STRsql = STRsql & " Cod_Modulo   like '%" & Trim(txtCod_Modulo.Text) & "%'  "
    Case 2: STRsql = STRsql & " Descripcion  like '%" & Trim(txtNombre_Modulo.Text) & "%' "
    Case 3: STRsql = " SELECT RTRIM(Cod_Modulo) as 'Codigo' , RTRIM(Descripcion) AS 'Descripción' FROM AC_MODULOS_PRODUCCION  "
    End Select
    
    txtCod_Modulo = ""
    txtNombre_Modulo = ""
    With frmBusqGeneral
        Set .oParent = Me
        .sQuery = STRsql
        .CARGAR_DATOS
        
        Codigo = ""
        Descripcion = ""
        
        iRows = .gexList.RowCount
        Set rstAux = .gexList.ADORecordset
        If .gexList.RowCount > 1 Then
            .Show vbModal
        ElseIf .gexList.RowCount = 1 Then
            Codigo = .gexList.Value(.gexList.Columns("CODIGO").Index)
            Descripcion = .gexList.Value(.gexList.Columns("DESCRIPCIóN").Index)
        End If
        
        If Codigo <> "" Then
            txtCod_Modulo = RTrim(Codigo)
            txtNombre_Modulo = RTrim(Descripcion)
            Codigo = "": Descripcion = ""
            TxtCod_Dimension.SetFocus
        End If
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
End Sub

Public Sub BUSCA_DIMENSION(Tipo As Integer)
    Select Case Tipo
        Case 1:
                    STRsql = "SELECT Des_dimensionCaja as Descripcion FROM CF_DimensionCaja WHERE Cod_DimensionCaja = '" & Trim(Me.TxtCod_Dimension.Text) & "'"
                    Me.TxtDes_Dimension.Text = Trim(DevuelveCampo(STRsql, cCONNECT))
                    txtPesoBruto.SetFocus
        Case 2, 3:
                    Dim oTipo As New frmBusqGeneral
                    Dim rs As New ADODB.Recordset
                    Set oTipo.oParent = Me
                    
                    If Tipo = 2 Then
                        oTipo.sQuery = "SELECT Cod_dimensionCaja as Codigo, Des_dimensionCaja as Descripcion FROM CF_DimensionCaja WHERE Des_DimensionCaja like '%" & Trim(TxtDes_Dimension.Text) & "%' order by 2"
                    Else
                        oTipo.sQuery = "SELECT Cod_dimensionCaja as Codigo, Des_dimensionCaja as Descripcion FROM CF_DimensionCaja order by 2"
                    End If
                    
                    oTipo.CARGAR_DATOS
                    oTipo.Show 1
                    If Codigo <> "" Then
                         Me.TxtCod_Dimension.Text = Trim(Codigo)
                         Me.TxtDes_Dimension.Text = Trim(Descripcion)
                         
                         lblPeso_Caja.Caption = "0.00"
                         lblPeso_Caja.Caption = DevuelveCampo("SELECT Peso_Caja_Vacia FROM CF_DimensionCaja WHERE Cod_DimensionCaja='" & Trim(TxtCod_Dimension.Text) & "'", cCONNECT)
                                                  
                         txtPesoBruto.SetFocus
                         Codigo = "": Descripcion = ""
                    End If
                    Set oTipo = Nothing
                    Set rs = Nothing
    End Select
End Sub


Sub SALVAR_DATOS(ByVal NumCodBarra As Long)
    On Error GoTo Salvar_DatosErr
    Dim STRsql As String
    Dim sCod_FabricaA As String, sCantidad_peso As Double
    
    
    Screen.MousePointer = vbHourglass
''''''''''''''''''''

    MODULO_EXTERNO

    Dim flgRetenido As String
    flgRetenido = IIf(chkRetenidoAcabado.Value = 1, "S", "N")
    
        STRsql = "EXEC AC_LECTURA_PRODUCCION_ENCAJADO '" & _
        NumCodBarra & "','" & _
        Me.fecRealizacion & "','" & _
        txtCod_Modulo & "','" & _
        IIf(sFlg_Captura = "M", txtPesoBruto, Txt_PesoManual) & "','" & _
        txtPesoNeto & "','" & _
        TxtCod_Dimension & "', '', '" & vusu & "', '" & ComputerName & "','" & flgRetenido & "','" & LblCod_Almacen.Caption & "','" & TxtNum_Movstk.Text & "','" & Trim(sFlg_Captura) & "'"

        ExecuteCommandSQL cCONNECT, STRsql

        Screen.MousePointer = vbDefault
        'MsgBox "Los datos fueron procesados con éxito.", vbInformation, "Mensaje"
        
        'CodBarra = Me.txtCodBarra
        codBarra = NumCodBarra
        
        '=======================================================
        ' LIMPIA LAS CAJAS DE TEXTO PARA CAPTURAR EL NUEVO PESO
        '=======================================================
            txtPesoBruto.Text = 0
            txtPesoNeto.Text = 0
            lblPeso_Caja = 0
         '=======================================================
        
        Nosalir = False
    Exit Sub
Salvar_DatosErr:
    Screen.MousePointer = vbDefault
    Nosalir = True
    Me.txtCodBarra.SetFocus
    
    SelectionText Me.txtCodBarra
    ErrorHandler Err, "Salvar_Datos"
End Sub

Private Sub LimpiaDatos()
txtCodBarra.Text = ""
txtCod_Modulo.Text = ""
TxtCod_Dimension.Text = ""
txtPesoBruto.Text = ""
txtPesoNeto.Text = ""
chkRetenidoAcabado.Value = 0
End Sub



Private Sub TxtNum_Movstk_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then TxtNum_Movstk.Text = Format(TxtNum_Movstk.Text, "000000"): FunctButt1.SetFocus
End Sub

Private Sub txtPesoBruto_Change()
'txtPesoBruto_KeyPress (13)
End Sub

Private Sub txtPesoBruto_GotFocus()
    SelectionText txtCodBarra
End Sub

Private Sub txtPesoBruto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtCodBarra.Text = ""
    txtCodBarra.SetFocus
End If
'    If KeyAscii = 13 Then
'        If Trim(txtPesoNeto.Text) = "" Then txtPesoNeto.Text = 0
'        If lblPeso_Caja.Caption = "" Then MsgBox "Debe ingresar las dimensiones de la caja", vbCritical, "Error": txtPesoBruto.Text = "0": Exit Sub
'
'        If CDbl(lblPeso_Caja.Caption) > 0 Then
'            txtPesoNeto.Text = CDbl(txtPesoBruto.Text) - CDbl(lblPeso_Caja.Caption)
'            'txtPesoNeto.SetFocus
'        Else
'            MsgBox "No existe el peso de la caja", vbCritical, "Error de Configuración"
'            Exit Sub
'        End If
'    Else
'        SoloNumeros txtPesoBruto, KeyAscii, True, 3, 6
'    End If
End Sub

Private Sub txtPesoNeto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'if Me.txtPesoNeto
        'If Me.txtPesoNeto > Me.txtPesoBruto Then
        '     MsgBox "Peso Neto debe Ser Menos a Peso Bruto.", vbInformation, "Mensaje"
        'Else
            If Frame2.Visible = True Then
                TxtNum_Movstk.SetFocus
            Else
                FunctButt1.SetFocus
            End If
        'End If
    Else
        SoloNumeros txtPesoNeto, KeyAscii, True, 3, 3
    End If
End Sub
Private Sub MUESTRA_DETALLE_TALLAS(ByVal NumCodBarra As Long)
    On Error GoTo ErrBusq
    
    'sTit = " MUESTRA_DETALLE_POR_ROLLO_POR_PARTIDA"
    Screen.MousePointer = VBRUN.MousePointerConstants.vbHourglass
        
    STRsql = "EXEC Sp_MuestraDetalleCajaIncompleta '" & NumCodBarra & "'"
    
    Set Reg = CargarRecordSetDesconectado(STRsql, cCONNECT)
    Set Me.GridTalla.ADORecordset = Reg
    Call setGridLayout
    Screen.MousePointer = VBRUN.MousePointerConstants.vbDefault
    GridTalla.SetFocus
    Exit Sub
ErrBusq:
ErrorHandler Err, "Muestra_Detalle_Tallas"
End Sub
Private Sub setGridLayout()
        
    With GridTalla
    
      
        .Columns("COD_CLIENTE").width = 0
        .Columns("COD_PURORD").width = 0
        .Columns("COD_LOTPURORD").width = 0
        .Columns("COD_ESTCLI").width = 0
        .Columns("COD_COLCLI").width = 0
       
        With .Columns("NUM_CAJA")
            .width = 1000
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("TALLA")
            .width = 1000
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
           With .Columns("Num_PrendaSegunCliente")
            .width = 1500
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
        End With
        With .Columns("Num_PrendasReales")
            .width = 1500
            .HeaderAlignment = jgexAlignCenter
            .TextAlignment = jgexAlignCenter
            .ColumnType = jgexIconAndText
            .DefaultIcon = 1
        End With
        
         
    End With
End Sub

Private Function Leer_Ini(Path_INI As String, Key As String, Default As Variant) As String

Dim bufer As String * 256
Dim Len_Value As Long

        Len_Value = GetPrivateProfileString(APPLICATION, _
                                         Key, _
                                         Default, _
                                         bufer, _
                                         Len(bufer), _
                                         Path_INI)
        
        Leer_Ini = Left$(bufer, Len_Value)

End Function
Private Function Grabar_Ini(Path_INI As String, Key As String, valor As Variant) As String

    WritePrivateProfileString APPLICATION, _
                                         Key, _
                                         valor, _
                                         Path_INI

End Function

Private Sub LeerValores(ByVal clave As String)
    Dim i As Long

    ' Enumerar los datos de la clave
    If obj_cQueryReg.EnumValues(valores_clave(), clave) Then
        ' Asignar los valores al combo (puertos)
        For i = 1 To UBound(valores_clave) Step 1
            ' si el valor tiene la palabra COM se agrega al combo
            If InStr(valores_clave(i), "COM") Then
                PuertosCom = valores_clave(i) + Chr(13)
            End If
        Next
    End If
    ' Borrar el contenido del array
    ReDim ma_scolKeys(0)
End Sub

Private Sub Form_Unload(Cancel As Integer)
If sFlg_Captura = "M" Then
    Desconectar_Balanza
End If
sFlg_Captura = ""
End Sub

Sub Desconectar_Balanza()
On Error GoTo FALLO

'----------------------------
'cmdConectar.Enabled = True
'cmdDesconectar.Enabled = False
'LblVisor.Visible = False
'ShpEstable.Visible = False
'LblKilos.Visible = False
'-----------------------------

If (MSComm.PortOpen = True) Then
    MSComm.PortOpen = False
End If
'LblPesada.Caption = "Desconectado..."
Kill "D:\ArchivosTerminal\BalanzaQuimicos.txt"
Exit Sub
FALLO:
If Err.Description <> "" Then MsgBox "Error al desconectar" & vbCrLf & Err.Description, vbInformation, "EL SISTEMA AVISA"

End Sub

Private Sub MSComm_OnComm()
On Error GoTo FALLO
'    inbuffer = inbuffer & MSComm.Input
    inbuffer = Replace(inbuffer & MSComm.Input, "0.000kg T", "")  'inbuffer & MSComm.Input
    Call Peso(inbuffer)
    'AbrePuertoComm
    Exit Sub
FALLO:
If Err.Description <> "" Then MsgBox "Error en MSComm_OnComm " & vbCrLf & Err.Description, vbInformation, "EL SISTEMA AVISA"
'Exit Sub
End Sub

Private Sub Peso(cadena As String)
    Dim linea() As String
    linea = Split(cadena, vbCrLf)
    Dim i As Integer
    For i = LBound(linea) To UBound(linea)
        If Len(linea(i)) = ValoresAlgoritmo.N_Caract_Cadena Then
            inbuffer = ""
            cadena = Trim(Mid$(linea(i), ValoresAlgoritmo.Pos_Inicio, ValoresAlgoritmo.N_Caracteres))
            '***********************************
            'Si es estable la comunicación se colore de verde el shape y
            'procedmos a guardar el peso en un archivo de Texto
            If Val(cadena) = txtPesoBruto.Text Then
'                txtPesoBruto.BackColor = vbGreen
                If (bandera) Then
                    Call GuardaPeso(Val(cadena))
                    'CierraPuertoComm
                    bandera = False
                End If
            Else
'                txtPesoBruto.BackColor = vbRed
                bandera = True
            End If
            '***********************************
'            Format(rs!Peso, "0.00")
            txtPesoBruto.Text = Format(Val(cadena), "00.000")
            'LblVisor.Caption = cadena
'            LblPesada.Caption = "Conectado"
'            If (MSComm.PortOpen = True) Then
'                MSComm.PortOpen = False
'            End If
            
            Exit For
        End If
    Next
   ' AbrePuertoComm
End Sub
Private Sub GuardaPeso(Peso As String)

'Open "D:\Archivos Terminal\Balanza.txt" For Append As #1
Open "D:\ArchivosTerminal\BalanzaQuimicos.txt" For Append As #1
Print #1, Peso
'Open "c:\prueba.txt" For Input As #1
Close #1
End Sub
Private Sub ConfiguraValoresAlgoritmo()
'If Cod_Balanza = "B001" Or Cod_Balanza = "B002" Then
'    ValoresAlgoritmo.N_Caract_Cadena = 11
'    ValoresAlgoritmo.Pos_Inicio = 3
'    ValoresAlgoritmo.N_Caracteres = 7
'ElseIf Cod_Balanza = "OH01" Then
    ValoresAlgoritmo.N_Caract_Cadena = 16
    ValoresAlgoritmo.Pos_Inicio = 6
    ValoresAlgoritmo.N_Caracteres = 8
'End If
End Sub

Public Sub CierraPuertoComm()
If (MSComm.PortOpen = True) Then
        MSComm.PortOpen = False
 End If
End Sub
Public Sub AbrePuertoComm()
If (MSComm.PortOpen = False) Then
        MSComm.PortOpen = True
 End If

End Sub
