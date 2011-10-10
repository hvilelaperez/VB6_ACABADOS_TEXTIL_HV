Attribute VB_Name = "Mod_principal"
Global B_db As New ADODB.Connection
Global B_sql As String
Global B_conexion As String
Global Const IDIOMA = "I"

Public Enum CodeMsg
    kMESSAGE_ERR_NOTEMPTY1 = 401
    kMESSAGE_ERR_FOUND1 = 402
    kMESSAGE_ERR_NOTFOUND1 = 403
    kMESSAGE_ERR_USERCONNECTFAIL1 = 405
    kMESSAGE_ERR_CODIGO_YA_REGISTRADO1 = 406
    kMESSAGE_ERR_HA_OCURRIDO_IMPREVISTO1 = 407
    kMESSAGE_ERR_REGISTRO_TIENE_TRANSAC_RELACIONADAS1 = 408
    kMESSAGE_ERR_FILE_NOT_FOUND1 = 409
    kMESSAGE_ERR_PROCESS_INSATISFACT1 = 410
    kMESSAGE_ERR_LOTEST_CLOSED1 = 456
    kMESSAGE_ERR_STYLE_HAVE_MORE_ESTPRO1 = 458
    kMESSAGE_INF_PROCESS_SATISFACTO1 = 102
    kMESSAGE_INF_NO_INIT_SEARCH1 = 103
    kMESSAGE_INF_DATA_NOTFOUND1 = 411
    kMESSAGE_INF_FILE_PRINT_OK1 = 104
    kMESSAGE_INF_NEW_CODIGO1 = 106
    kMESSAGE_INF_DATA_SAVE1 = 107
    kMESSAGE_INF_DATA_DELETE1 = 108
    
    kMESSAGE_WAR_ENABLED_DELETED1 = 301
    kMESSAGE_WAR_CONFIR_CHANGES1 = 302
    
    kMESSAGE_ASK_PRINT_FILE1 = 201
    kMESSAGE_ASK_EXIT_SYSTEM1 = 202
    kMESSAGE_ASK_PROCESS1 = 203
    kMESSAGE_ASK_MAILING_FILE1 = 204
    kMESSAGE_ASK_DELETE_PURORD1 = 207
    kMESSAGE_ASK_DELETE_LOTEST1 = 208
    
    
    
    kMESSAGE_ERR_VALIDA_COD_CLIENTE1 = 413
    kMESSAGE_ERR_VALIDA_NOM_CLIENTE1 = 414
    kMESSAGE_ERR_VALIDA_DES_CLIENTE1 = 415
    kMESSAGE_ERR_VALIDA_DES_DIVISION1 = 416
    kMESSAGE_ERR_VALIDA_COD_DIVISION1 = 417
    kMESSAGE_ERR_VALIDA_DES_COLOR1 = 418
    kMESSAGE_ERR_VALIDA_COD_COLOR1 = 419
    kMESSAGE_ERR_VALIDA_COD_ESTCLI1 = 420
    kMESSAGE_ERR_VALIDA_NOM_ESTCLI1 = 421
    kMESSAGE_ERR_VALIDA_TIP_ESTCLI1 = 422
    kMESSAGE_ASK_NUEVO_ESTCLI1 = 205
    kMESSAGE_ASK_NUEVO_PURORD1 = 206
    
    kMESSAGE_ERR_VALIDA_COD_COMI1 = 423
    kMESSAGE_ERR_VALIDA_DES_COMI1 = 424
    
    kMESSAGE_ERR_VALIDA_COD_DESTINO1 = 425
    kMESSAGE_ERR_VALIDA_DES_DESTINO1 = 426
    kMESSAGE_ERR_VALIDA_COD_FABRICA1 = 427
    kMESSAGE_ERR_VALIDA_ABR_FABRICA1 = 428
    kMESSAGE_ERR_VALIDA_NOM_FABRICA1 = 429
    kMESSAGE_ERR_VALIDA_DES_FABRICA1 = 430
    kMESSAGE_ERR_VALIDA_DIR_FABRICA1 = 431
    kMESSAGE_ERR_VALIDA_TEL_FABRICA1 = 432
    
    kMESSAGE_ERR_VALIDA_COD_MONEDA1 = 433
    kMESSAGE_ERR_VALIDA_DES_MONEDA1 = 434
    
    kMESSAGE_ERR_VALIDA_COD_ORGANIZ1 = 435
    kMESSAGE_ERR_VALIDA_DES_ORGANIZ1 = 436
    
    kMESSAGE_ERR_VALIDA_COD_PAGO1 = 437
    kMESSAGE_ERR_VALIDA_DES_PAGO1 = 438
    
    kMESSAGE_ERR_VALIDA_COD_FABRES1 = 439
    kMESSAGE_ERR_VALIDA_COD_CLIRES1 = 440
    kMESSAGE_ERR_VALIDA_RES_CLIENTE1 = 441
    
    kMESSAGE_ERR_VALIDA_COD_TEMP1 = 442
    kMESSAGE_ERR_VALIDA_DES_TEMP1 = 443
     
    
    kMESSAGE_ERR_VALIDA_PORC_CLIENTE1 = 444
    
    kMESSAGE_ERR_VALIDA_COD_TIPEMB1 = 445
    kMESSAGE_ERR_VALIDA_DES_TIPEMB1 = 446
    
    kMESSAGE_ERR_VALIDA_COD_TIPPRE1 = 447
    kMESSAGE_ERR_VALIDA_DES_TIPPRE1 = 448
    
    kMESSAGE_ERR_VALIDA_COD_UM1 = 449
    kMESSAGE_ERR_VALIDA_DES_UM1 = 450
    
    kMESSAGE_ERR_VALIDA_ANO_MES1 = 451
    
    kMESSAGE_ERR_VALIDA_SERIE1 = 452
    
    kMESSAGE_ERR_VALIDA_FACTURA1 = 453
    kMESSAGE_ERR_ASIGN_STYLE_TEMCLI1 = 457
    kMESSAGE_ERR_EXIST_CLIENT1 = 459
    kMESSAGE_ERR_NOT_RIGHT_OPTION1 = 460
    kMESSAGE_ERR_INVALID_SELECC1 = 461

End Enum


Sub AVANZA(ByVal Tecla As Integer)
    Select Case Tecla
        Case 13, 40: SendKeys "{TAB}", True
        Case 38: SendKeys "+{TAB}", True
    End Select
End Sub
'Sub Informa(ByVal Mens As String, Optional ByVal amensaje As clsMensaje)
'If Mens <> "" Then
'    Dim rpta As Byte
'    rpta = MsgBox(Mens, vbInformation, "Informa")
'    Exit Sub
'End If
'Dim aMess(4)
'LoadMessage aMess, amensaje.Codigo
'amensaje.ShowMsg (aMess)
'End Sub
'
'Public Sub LoadMessage(ByRef aMess As Variant, ByVal iIndex As Integer)
'aMess(0) = aMessage(iIndex).tipo
'aMess(1) = aMessage(iIndex).Code
'If iLanguage = 1 Then
'        aMess(2) = aMessage(iIndex).Description
'    Else
'        aMess(2) = aMessage(iIndex).Description2
'    End If
'aMess(3) = aMessage(iIndex).HelpID
'aMess(4) = aMessage(iIndex).Tag
'End Sub

Function Pregunta(ByVal Mens As String) As Byte
    Pregunta = MsgBox(Mens, vbQuestion + vbYesNo, "Pregunta")
End Function

Function FixNulos(wtexto As Variant, wTipo As Integer)
   If IsNull(wtexto) Or Len(Trim(wtexto)) = 0 Then
      Select Case wTipo
        Case 2, 3, 4, 5
           wtexto = 0
        Case 7
           wtexto = Empty '(" Empty 'Format$("", "mm/dd/yyyy")
        Case 8
           wtexto = ""
        Case 11
           wtexto = False
      End Select
   End If
   FixNulos = wtexto
End Function

Public Sub Mensaje(ByVal oCodeMsg As MESSAGECODE)

Dim amensaje As clsMessages
Set amensaje = New clsMessages

amensaje.Codigo = oCodeMsg
amensaje.ShowMesage (iLanguage)

End Sub

Public Sub Errores1(sCodigo As Long)
Dim oCode As CodeMsg
Dim oMessage As clsMessages
Dim sMess As String
Dim iPos As Integer

    Select Case sCodigo
        Case "9999"
            oCode = kMESSAGE_ERR_CODIGO_YA_REGISTRADO1
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            Call oMessage.ShowMesage(iLanguage)
        Case Else
            sMess = Err.Description
            iPos = InStr(1, sMess, "SERVER]", 1)
            If iPos > 0 Then
                sMess = Mid(sMess, iPos + 7)
            End If
            oCode = kMESSAGE_ERR_HA_OCURRIDO_IMPREVISTO1
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            oMessage.OptionalText = Chr(13) & sMess
            
            Call oMessage.ShowMesage(iLanguage)

    End Select

Set oMessage = Nothing
End Sub


Public Sub errores(sCodigo As Long)
Dim oCode As CodeMsg
Dim oMessage As clsMessages
Dim aMess(4) As Variant
Dim sMess As String
Dim iPos As Integer

    Select Case sCodigo
        Case "9999"
            oCode = kMESSAGE_ERR_CODIGO_YA_REGISTRADO
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            Call LoadMessage(aMess, oCode)
            Call oMessage.ShowMesage(iLanguage)
            'Aviso "El Código ya ha sido registrado.  ", 1

'        Case -2147217900, -2147211505
'            oCode = KMESSAGE_ERR_REGISTRO_TIENE_TRANSAC_RELACIONADAS
'            Set omessage = New clsMessages
'            omessage.Codigo = oCode
'            Call LoadMessage(amess, oCode)
'            Call omessage.ShowMesage(iLanguage)

            'Aviso "No se puede efectuar la operación debido a que el registro ha sido asignado a otras Tablas", 1
        Case Else
            sMess = Err.Description
            iPos = InStr(1, sMess, "SERVER]", 1)
            If iPos > 0 Then
                sMess = Mid(sMess, iPos + 7)
            End If
            oCode = kMESSAGE_ERR_HA_OCURRIDO_IMPREVISTO
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            'oMessage.AddText = Chr(13) & " El mensaje de Error es : " & Err.Number
            oMessage.OptionalText = Chr(13) & sMess   ' Err.Description
            Call LoadMessage(aMess, oCode)
            Call oMessage.ShowMesage(iLanguage)

            'Aviso "Ha ocurrido un imprevisto !!!  " & Chr(13) & _
            'Chr(13) & "El mensaje de Error es : " & Err.Description & _
            'Chr(13) & "El Nro. de Error es : " & Err.Number, 1
    End Select

Set oMessage = Nothing
End Sub


Public Sub LoadMessage(ByRef aMess As Variant, ByVal iIndex As Integer)
aMess(0) = aMessage(iIndex).Tipo
aMess(1) = aMessage(iIndex).Code
If iLanguage = 1 Then
        aMess(2) = aMessage(iIndex).Description
    Else
        aMess(2) = aMessage(iIndex).Description
    End If
aMess(3) = aMessage(iIndex).HelpID
aMess(4) = aMessage(iIndex).Tag
End Sub

Public Function LPad(InString As String, _
                        NumChar As Integer, _
                        Optional Char As Variant) As String
                        
    Dim WithThisChar As String
    Dim StringChar As String
    Dim iIndex As Integer
    
    StringChar = ""
    WithThisChar = IIf(IsMissing(Char), Space$(1), Char)
    
    For iIndex = 1 To NumChar - Len(InString)
        StringChar = StringChar + WithThisChar
    Next
    
    LPad = StringChar + InString

End Function

