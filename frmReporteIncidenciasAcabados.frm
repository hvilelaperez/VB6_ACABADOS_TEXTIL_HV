VERSION 5.00
Object = "{4BF46141-D335-11D2-A41B-B0AB2ED82D50}#1.0#0"; "MDIExtender.ocx"
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.ocx"
Begin VB.Form frmReporteIncidenciasAcabados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "  Reporte de Incidencias de Acabados"
   ClientHeight    =   4980
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   19395
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4980
   ScaleWidth      =   19395
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   735
      Left            =   5520
      TabIndex        =   6
      Top             =   0
      Width           =   5295
      Begin VB.TextBox txtValorMinuto 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   4200
         Locked          =   -1  'True
         TabIndex        =   10
         Top             =   240
         Width           =   735
      End
      Begin VB.TextBox txtTC 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   1560
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Ultimo Valor Minuto"
         Height          =   255
         Left            =   2640
         TabIndex        =   9
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Cambio"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   5295
      Begin MSComCtl2.DTPicker dtpDesde 
         Height          =   375
         Left            =   960
         TabIndex        =   2
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   112066561
         CurrentDate     =   43334
      End
      Begin MSComCtl2.DTPicker dtpHasta 
         Height          =   375
         Left            =   3600
         TabIndex        =   3
         Top             =   240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   661
         _Version        =   393216
         Format          =   112066561
         CurrentDate     =   43334
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Desde"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Hasta"
         Height          =   255
         Left            =   2880
         TabIndex        =   4
         Top             =   240
         Width           =   615
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grid 
      Height          =   4035
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   19095
      _ExtentX        =   33681
      _ExtentY        =   7117
      _Version        =   393216
      Cols            =   28
      FixedCols       =   0
      FocusRect       =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   28
   End
   Begin VB.Frame Frame4 
      Height          =   780
      Left            =   12060
      TabIndex        =   11
      Top             =   -45
      Width           =   3765
      Begin FunctionsButtons.FunctButt fBotonera 
         Height          =   525
         Left            =   240
         TabIndex        =   12
         Top             =   135
         Width           =   3240
         _ExtentX        =   5715
         _ExtentY        =   926
         Custom          =   $"frmReporteIncidenciasAcabados.frx":0000
         Orientacion     =   0
         Style           =   0
         Language        =   1
         TypeImageList   =   0
         ControlWidth    =   1000
         ControlHeigth   =   500
         ControlSeparator=   100
      End
   End
   Begin MDIEXTENDERLibCtl.MDIExtend MDIExtend1 
      Left            =   18240
      Top             =   120
      _cx             =   847
      _cy             =   847
      PassiveMode     =   0   'False
   End
End
Attribute VB_Name = "frmReporteIncidenciasAcabados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim iColumna As Integer
Dim Rs As ADODB.Recordset
Dim sSeguridad  As String
Dim oo As Object
Dim Ruta As String

Private Sub fBotonera_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    If CDbl(txtTC) = 0 Then
        MsgBox "Tipo de Cambio Cero, comuniquese con el Área Contable", vbCritical + vbOKOnly, "Sistema"
        Exit Sub
    End If

    Select Case ActionName
        Case "BUSCAR"
            LlenarGrid

        Case "IMPRIMIR"
            If Trim(grid.TextMatrix(1, 0)) = "" Then
                MsgBox "NO hay registros a mostrar", vbCritical + vbOKOnly, "Sistema"
                Exit Sub
            End If

            Ruta = vRuta & "\rptIncidenciasAcabados.xlt"
            Screen.MousePointer = 11
            Set oo = CreateObject("excel.application")
            oo.Workbooks.Open Ruta
            oo.Visible = True
            oo.DisplayAlerts = False

            oo.Run "Reporte", Rs, txtTC, txtValorMinuto
            Set oo = Nothing
            Screen.MousePointer = 0

        Case "VALIDAR"
            If Trim(grid.TextMatrix(1, 0)) = "" Then
                MsgBox "No hay registros a Validar", vbCritical + vbOKOnly, "Sistema"
                Exit Sub
            End If
            
            If Trim(grid.TextMatrix(grid.Row, 18)) <> "" Then
                MsgBox "Incidencia ya fue Validada", vbCritical + vbOKOnly, "Sistema"
                Exit Sub
            End If

            Dim frmVal As New frmValidar
            With frmVal
                .sNIncidencia = grid.TextMatrix(grid.Row, 26)
                .Show 1
                LlenarGrid
            End With
    End Select
End Sub

Private Sub Form_Load()
    grid.FormatString = "AÑO|MES|SEMANA|DIA|FECHA|MODULO|HORA INICIO|HORA FIN|OPERARIO|MINUTOS|HORAS PARO|COSTO  S/.|COSTO  $|CODIGO|RESPONSABLE|MOTIVO|DESCRIPCION MOTIVO|VALIDACION|AUDITOR |OBSERVACION|FECHA VALIDACION|OP|CLIENTE|ESTILO|USUARIO|FECHA REGISTRO"

    grid.ColWidth(0) = 800
    grid.ColAlignmentFixed(0) = flexAlignCenterCenter
    grid.ColAlignment(0) = flexAlignCenterCenter
    
    grid.ColWidth(1) = 800
    grid.ColAlignmentFixed(1) = flexAlignCenterCenter
    grid.ColAlignment(1) = flexAlignCenterCenter
    
    grid.ColWidth(2) = 900
    grid.ColAlignmentFixed(2) = flexAlignCenterCenter
    grid.ColAlignment(2) = flexAlignCenterCenter

    grid.ColWidth(3) = 1200
    grid.ColAlignmentFixed(3) = flexAlignCenterCenter
    grid.ColAlignment(3) = flexAlignLeftCenter

    grid.ColWidth(4) = 1100
    grid.ColAlignmentFixed(4) = flexAlignCenterCenter
    grid.ColAlignment(4) = flexAlignCenterCenter

    grid.ColWidth(5) = 1300
    grid.ColAlignmentFixed(5) = flexAlignCenterCenter
    grid.ColAlignment(5) = flexAlignCenterCenter

    grid.ColWidth(6) = 1200
    grid.ColAlignmentFixed(6) = flexAlignCenterCenter
    grid.ColAlignment(6) = flexAlignCenterCenter
    
    grid.ColWidth(7) = 1000
    grid.ColAlignmentFixed(7) = flexAlignCenterCenter
    grid.ColAlignment(7) = flexAlignCenterCenter
    
    grid.ColWidth(8) = 1000
    grid.ColAlignmentFixed(8) = flexAlignCenterCenter
    grid.ColAlignment(8) = flexAlignRightCenter
    
    grid.ColWidth(9) = 1200
    grid.ColAlignmentFixed(9) = flexAlignCenterCenter
    grid.ColAlignment(9) = flexAlignRightCenter
    
    grid.ColWidth(10) = 1200
    grid.ColAlignmentFixed(10) = flexAlignCenterCenter
    grid.ColAlignment(10) = flexAlignRightCenter
    
    grid.ColWidth(11) = 1200
    grid.ColAlignmentFixed(11) = flexAlignCenterCenter
    grid.ColAlignment(11) = flexAlignRightCenter
    
    grid.ColWidth(12) = 1300
    grid.ColAlignmentFixed(12) = flexAlignCenterCenter
    grid.ColAlignment(12) = flexAlignCenterCenter

    grid.ColWidth(13) = 1000
    grid.ColAlignmentFixed(13) = flexAlignCenterCenter
    grid.ColAlignment(13) = flexAlignLeftCenter
    
    grid.ColWidth(14) = 1800
    grid.ColAlignmentFixed(14) = flexAlignCenterCenter
    grid.ColAlignment(14) = flexAlignLeftCenter
    
    grid.ColWidth(15) = 2300
    grid.ColAlignmentFixed(15) = flexAlignCenterCenter
    grid.ColAlignment(15) = flexAlignLeftCenter
    
    grid.ColWidth(16) = 2500
    grid.ColAlignmentFixed(16) = flexAlignCenterCenter
    grid.ColAlignment(16) = flexAlignLeftCenter
    
    grid.ColWidth(17) = 1700
    grid.ColAlignmentFixed(17) = flexAlignCenterCenter
    grid.ColAlignment(17) = flexAlignLeftCenter
    
    grid.ColWidth(18) = 2500
    grid.ColAlignmentFixed(18) = flexAlignCenterCenter
    grid.ColAlignment(18) = flexAlignLeftCenter

    grid.ColWidth(19) = 2000
    grid.ColAlignmentFixed(19) = flexAlignCenterCenter
    grid.ColAlignment(19) = flexAlignLeftCenter
    
    grid.ColWidth(20) = 1700
    grid.ColAlignmentFixed(20) = flexAlignCenterCenter
    grid.ColAlignment(20) = flexAlignCenterCenter
    
    grid.ColWidth(21) = 1000
    grid.ColAlignmentFixed(21) = flexAlignCenterCenter
    grid.ColAlignment(21) = flexAlignLeftCenter
    
    grid.ColWidth(22) = 2000
    grid.ColAlignmentFixed(22) = flexAlignCenterCenter
    grid.ColAlignment(22) = flexAlignLeftCenter
    
    grid.ColWidth(23) = 1000
    grid.ColAlignmentFixed(23) = flexAlignCenterCenter
    grid.ColAlignment(23) = flexAlignCenterCenter
    
    grid.ColWidth(24) = 2000
    grid.ColAlignmentFixed(24) = flexAlignCenterCenter
    grid.ColAlignment(24) = flexAlignLeftCenter
    
    grid.ColWidth(25) = 1500
    grid.ColAlignmentFixed(25) = flexAlignCenterCenter
    grid.ColAlignment(25) = flexAlignCenterCenter
    
    grid.ColWidth(26) = 0
    
    dtpDesde.Value = Date
    dtpHasta.Value = Date

    Set Rs = New ADODB.Recordset
    Rs.CursorLocation = adUseClient

    Rs.Open "usp_Get_TipoCambio", cCONNECT, adOpenKeyset, adLockPessimistic
    If Not Rs.EOF And Rs.RecordCount > 0 Then
        txtTC = Format(Rs.Fields(0), "###,###,##0.##0")
    Else
        txtTC = DevuelveCampo("usp_Get_Last_TipoCambio", cCONNECT)
    End If

    If Rs.State = adStateOpen Then Rs.Close
    Rs.Open "usp_Get_ValorMinuto", cCONNECT, adOpenKeyset, adLockPessimistic
    If Not Rs.EOF And Rs.RecordCount > 0 Then
        txtValorMinuto = Format(Rs.Fields(0), "###,###,##0.##0")
    Else
        txtValorMinuto = "0.000"
    End If
    Set Rs = Nothing
End Sub

Public Sub LlenarGrid()
    grid.Rows = 2
    For iColumna = 0 To grid.Cols - 1
        grid.TextMatrix(1, iColumna) = ""
    Next

    Set Rs = New ADODB.Recordset
    Rs.CursorLocation = adUseClient

    If Rs.State = adStateOpen Then Rs.Close
    Rs.Open "exec usp_get_reporte_incidencias_acabados '" & dtpDesde & "','" & dtpHasta.Value & "'," & CDbl(txtValorMinuto) & "," & CDbl(txtTC) & "", cCONNECT, adOpenKeyset, adLockPessimistic

    If Rs.State = adStateOpen Then
        If Rs.RecordCount > 0 Then
            Do While Not Rs.EOF
                grid.TextMatrix(grid.Rows - 1, 0) = Trim(Rs.Fields(0))
                grid.TextMatrix(grid.Rows - 1, 1) = Trim(Rs.Fields(1))
                grid.TextMatrix(grid.Rows - 1, 2) = Trim(Rs.Fields(2))
                grid.TextMatrix(grid.Rows - 1, 3) = Trim(Rs.Fields(3))
                grid.TextMatrix(grid.Rows - 1, 4) = Trim(Rs.Fields(4))
                grid.TextMatrix(grid.Rows - 1, 5) = Trim(Rs.Fields(5))
                grid.TextMatrix(grid.Rows - 1, 6) = Trim(Rs.Fields(6))
                grid.TextMatrix(grid.Rows - 1, 7) = Trim(Rs.Fields(7))
                grid.TextMatrix(grid.Rows - 1, 8) = Trim(Rs.Fields(8))
                grid.TextMatrix(grid.Rows - 1, 9) = Format(Trim(Rs.Fields(9)), "###,###,##0.#0")
                grid.TextMatrix(grid.Rows - 1, 10) = Format(Trim(Rs.Fields(10)), "###,###,##0.#0")
                grid.TextMatrix(grid.Rows - 1, 11) = Format(Trim(Rs.Fields(11)), "###,###,##0.#0")
                grid.TextMatrix(grid.Rows - 1, 12) = Format(Trim(Rs.Fields(12)), "###,###,##0.#0")
                grid.TextMatrix(grid.Rows - 1, 13) = Trim(Rs.Fields(13))
                grid.TextMatrix(grid.Rows - 1, 14) = Trim(Rs.Fields(14))
                grid.TextMatrix(grid.Rows - 1, 15) = Trim(Rs.Fields(15))
                grid.TextMatrix(grid.Rows - 1, 16) = Trim(Rs.Fields(16))
                grid.TextMatrix(grid.Rows - 1, 17) = Trim(Rs.Fields(17))
                grid.TextMatrix(grid.Rows - 1, 18) = Trim(Rs.Fields(18))
                grid.TextMatrix(grid.Rows - 1, 19) = Trim(Rs.Fields(19))
                grid.TextMatrix(grid.Rows - 1, 20) = Trim(Rs.Fields(20))
                grid.TextMatrix(grid.Rows - 1, 21) = Trim(Rs.Fields(21))
                grid.TextMatrix(grid.Rows - 1, 22) = Trim(Rs.Fields(22))
                grid.TextMatrix(grid.Rows - 1, 23) = Trim(Rs.Fields(23))
                grid.TextMatrix(grid.Rows - 1, 24) = Trim(Rs.Fields(24))
                grid.TextMatrix(grid.Rows - 1, 25) = Trim(Rs.Fields(25))
                grid.TextMatrix(grid.Rows - 1, 26) = Trim(Rs.Fields(26))
                
                Rs.MoveNext
                If Not Rs.EOF Then grid.Rows = grid.Rows + 1
            Loop
            Colorear
        End If
    End If
End Sub

Private Sub Colorear()
    For iFila = 1 To grid.Rows - 1
        If grid.TextMatrix(iFila, 17) = "APROBADO" Then
            grid.Row = iFila
            grid.col = 17
            grid.CellBackColor = &H80FF80
            grid.CellForeColor = &H80000012
            GoTo pasa
        End If
        
        If grid.TextMatrix(iFila, 17) = "OBSERVADO" Then
            grid.Row = iFila
            grid.col = 17
            grid.CellBackColor = &H80FFFF
            grid.CellForeColor = &H80000012
            GoTo pasa
        End If
        
        If grid.TextMatrix(iFila, 17) = "PENDIENTE" Then
            grid.Row = iFila
            grid.col = 17
            grid.CellBackColor = &H8080FF
            grid.CellForeColor = &H80000012
            GoTo pasa
        End If
        
        grid.Row = iFila
        grid.col = 17
        grid.CellBackColor = &H8000000F
        grid.CellForeColor = &H80000012
pasa:
    Next
End Sub

