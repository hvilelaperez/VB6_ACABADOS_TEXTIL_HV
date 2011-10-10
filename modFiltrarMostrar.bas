Attribute VB_Name = "modFiltrarMostrar"
Option Explicit
Public oTablasEst As Object





Public Sub EjecutaOpcionDLL(ByRef objFormDLL As Object, ByVal sNameOpcion As String, perfil As String, empresa As String, ByRef FormMe As Object, ByVal bEjecutaFunctionParent As Boolean)
On Error GoTo EjecutaOpcionMenu
    Dim oFormObjDLL  As Object
    Dim rutexe As String
    Dim nomfor As String
    Dim cod_padre As String
    Dim des_opcion As String
    Dim tDllName As String
    Dim sOpcion As String
    Dim lValDev As Long
    Dim nivel As Integer
    Dim Tipo As String
    Dim icono As String
    Dim ReadmeDoc As String
    
    On Error GoTo EjecutaOpcionMenu
    Get_Datos_form sNameOpcion, rutexe, nomfor, nivel, Tipo, icono, cod_padre, des_opcion

    sOpcion = Tipo
    
    tDllName = rutexe
    
    If sOpcion = "C" Or sOpcion = "P" Or sOpcion = "M" Then
                
        Set oFormObjDLL = Nothing
        sDllName = tDllName
        If objFormDLL Is Nothing Then
            Set objFormDLL = CreateObject(sDllName & ".clsForm")
        End If
        
                        
        Set oFormObjDLL = objFormDLL.GetForm(nomfor)
        If Not (oFormObjDLL Is Nothing) Then
            objFormDLL.Cod_Empresa = empresa
            objFormDLL.UserName = vusu
            objFormDLL.Cod_Perfil = vper
            objFormDLL.Rutas = App.Path
            objFormDLL.Cod_Opcion = sNameOpcion
            objFormDLL.ConnectEmpresa = cCONNECT
            objFormDLL.ConnectSeguridad = cSEGURIDAD
            objFormDLL.Language = iLanguage
            objFormDLL.Parent = FormMe
            If bEjecutaFunctionParent Then
                FormMe.CargaValores oFormObjDLL
            End If
            
            On Error GoTo EjecutaOpcionMenu
            If sOpcion = "M" Then
                oFormObjDLL.Show
            Else
                oFormObjDLL.Show vbModal
                FormMe.RetornaValores oFormObjDLL
            End If
            
            Set oFormObjDLL = Nothing
        End If
    End If
     Exit Sub
EjecutaOpcionMenu:
    ErrorHandler Err, "EjecutaOpcionMenu"
    Set oFormObjDLL = Nothing
End Sub




