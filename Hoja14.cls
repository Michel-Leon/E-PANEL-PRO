' Hoja dise?o
Public Altura As String
Public Ancho As String, AnchoLISAS As String
Public Profundidad As String
Public IP As String, Color As String

'==== ENVOLVENTES
Private sub TipoVista_Change()
    dim dato as string
    dato = Me.Oleobjects("TipoVista").object.value
    with Me.Oleobjects("Adicional").object
        .clear
        select case dato
            case "Superior"
                .additem "Angulo Izaje"
                .additem "Cancamos"
            case "Inferior"
                .Additem "NA"
        End select
    end with
end Sub 
'====ACCESORIOS
    Private Sub ElementoACC_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("ElementoACC").Object.Value
        With Me.OLEObjects("VistaACC").Object
            .Clear
            Select Case Dato
                Case "Cancamos"
                    .AddItem "Frontal"
                Case "Angulo"
                    .AddItem "Frontal-700"
                    .AddItem "Frontal-900"
                    .AddItem "Frontal-1100"
                    .AddItem "Frontal-1200"
                Case "Ventilacion"
                    .AddItem "Frontal-700"
                End Select
        End With
    End Sub

Public Sub Worksheet_Activate()
    Extraer_datos
    Cerrar_Todos_Menus
    '======= Envolventes
        with Me.Oleobjects("TipoVista").object
            .clear
            .additem "Superior"
            .additem "Inferior"
        end with
        with Me.Oleobjects("AnchoENV2").object
            .clear
            select case Ancho
                case "700"
                    .additem "700"
                case "900"  
                    .additem "700X200"  
                    .additem "200X700"
                Case "1100"
                    .additem "700X400"
                    .Additem "400X700"
                    .additem "200X700X200" 
                case "1200"
                    .additem "1200"
                Case "1300"
                    .additem "200X700X400" 
                    .additem "400X700X200" 
            end select
        end with
    '=============== ACCESORIOS METALMECANICOS
        With Me.OLEObjects("ElementoACC").Object
            .Clear
            .AddItem "Cancamos"
            .AddItem "Angulo"
            .AddItem "Ventilacion"
        End With
    '=============COTAS
        With Me.OLEObjects("Cotas").Object
            .Clear
            .AddItem "Altura: 2200"
            .AddItem "Altura: 2300"
            .AddItem "Ancho: 700"
            .AddItem "Ancho: 900"
            .AddItem "Ancho: 1100"
            .AddItem "Ancho: 1200"
            .AddItem "Ancho: 1300"
            .AddItem "Profundidad: 600"
            .AddItem "Profundidad: 1000"
            .AddItem "Profundidad: 1200"
        End With
    '=============ACOMETIDA
        With Me.OLEObjects("TipoAcometida").Object
            .Clear
            .additem "200"
            .additem "700"
        end with

    '============== COLORES
        With Me.OLEObjects("ColorConf").Object
            .Clear
            .AddItem ""
            .AddItem "RAL 7032" ' estandar
            .AddItem "RAL 9003" ' segundario
        End With
End Sub
'--- Llena un ComboBox ActiveX a partir de una cadena separada por comas
Private Sub LlenarCombo(cbo As Object, ByVal datos As String)
    Dim partes() As String
    Dim i As Long
    Dim item As String
    cbo.Clear
    If Len(Trim$(datos)) = 0 Then Exit Sub
    partes = Split(datos, ",")
    For i = LBound(partes) To UBound(partes)
        item = Trim$(partes(i))
        If Len(item) > 0 Then cbo.AddItem item
    Next i
    If cbo.ListCount = 1 Then cbo.ListIndex = 0   ' si hay uno solo, lo selecciona
End Sub
Public Sub Extraer_datos()
    ' EXTRAER DATOS DE DIMENSIONES
    Altura = CStr(Me.Range("A1").Value)
    Ancho = CStr(Me.Range("A2").Value)
    IP = CStr(Me.Range("A4").Value)
    Profundidad = CStr(Me.Range("A3").Value)
    AnchoLISAS = CStr(Me.Range("A5").Value)
    LlenarCombo Me.OLEObjects("ProfundidadENV").Object, Profundidad
    'msgbox MenuUnidades
End Sub
Public Sub Buscar_Envolventes()
    '========================
        celda = "JW87"
        ThisWorkbook.Sheets("vista_S_IN").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("vista_S_IN")
    '========================
    Dim dato1 As String, dato2 As String, dato3 as string,dato4 as string
    dato1 = Me.OLEObjects("TipoVista").Object.Value
        select case dato1
            case "Superior"
                dato1 = "DSUP_"
            Case "Inferior"
                dato1 = "DINF_"
        End select
    dato2 = Me.OLEObjects("AnchoENV2").Object.Value
    dato3 = Me.Oleobjects("ProfundidadENV").Object.Value
    dato4 = Me.Oleobjects("Adicional").object
        select case dato4
            case "Angulo Izaje" : dato4 = "ANZ"
            Case "Cancamos" : dato4 = "CCM"
        End select
    ResultadoENV = dato1 & dato2 & "X" & dato3 & "X" & dato4
    'MSgbox "ResultadoENV: " & ResultadoENV
    MoverBloque ResultadoENV, "Superior_Inferior", wsActual, celda
End Sub
Public Sub Buscar_Accesorios()
    '========================
        celda = "JW87"
        ThisWorkbook.Sheets("vista_S_IN").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("vista_S_IN")
    '========================
    Dim dato1 As String, dato2 As String
    dato1 = Me.OLEObjects("ElementoACC").Object.Value
    dato2 = Me.OLEObjects("VistaACC").Object.Value
    Select Case dato2
        Case "Frontal"
            dato2 = "Fro"
        Case "Frontal-700"
            dato2 = "FroX700"
        Case "Frontal-900"
            dato2 = "FroX900"
        Case "Frontal-1100"
            dato2 = "FroX1100"
        Case "Frontal-1200"
            dato2 = "FroX1200"
    End Select
    ResultadoACC = "ACC_" & dato1 & "X" & dato2
    'MSgbox "ResultadoACC: " & ResultadoACC
    MoverBloque ResultadoACC, "Accesorios MTM", wsActual, celda
End Sub
Public Sub Buscar_Cotas()
    '========================
        celda = "JW82"
        ThisWorkbook.Sheets("vista_S_IN").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("vista_S_IN")
    '========================
    Dim dato1 As String
    dato1 = Me.OLEObjects("Cotas").Object.Value
    Select Case dato1
        Case "Altura: 2200"
            dato1 = "CA_2200"
        Case "Altura: 2300"
            dato1 = "CA_2300"
        Case "Ancho: 700"
            dato1 = "CA_700"
        Case "Ancho: 900"
            dato1 = "CA_900"
        Case "Ancho: 1100"
            dato1 = "CA_1100"
        Case "Ancho: 1200"
            dato1 = "CA_1200"
        Case "Ancho: 1300"
            dato1 = "CA_1300"
        Case "Profundidad: 600"
            dato1 = "CSP_600"
        Case "Profundidad: 1000"
            dato1 = "CSP_1000"
        Case "Profundidad: 1200"
            dato1 = "CSP_1200"
    End Select
    ResultadoCOT = dato1
    'MSgbox "ResultadoCOT: " & ResultadoCOT
    MoverBloque ResultadoCOT, "Cotas", wsActual, celda
End Sub
Public sub Buscar_acometidas()
    '========================
        celda = "JW82"
        ThisWorkbook.Sheets("vista_S_IN").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("vista_S_IN")
    '========================
    Dim dato1 As String
    dato1 = Me.OLEObjects("TipoAcometida").Object.Value
    ResultadoENV = "AcometidaX" & dato1
    'MSgbox "ResultadoCOT: " & ResultadoCOT
    MoverBloque ResultadoENV, "Superior_Inferior", wsActual, celda
End sub
Public Sub Cambiodecolor() 'Vista frontal
    Dim ws As Worksheet
    Dim celda As Range
    Dim valorColor As String
    Dim colorDestino As Long
    
    ' Obtener el valor del color desde la portada
    valorColor = Me.OLEObjects("ColorConf").Object.Value
    Set ws = ThisWorkbook.Sheets("vista_S_IN")
    ' Definir color destino seg�n el valor
    Select Case valorColor
        Case "RAL 7035": colorDestino = RGB(197, 199, 196)
        Case "RAL 7032": colorDestino = RGB(181, 176, 161)
        Case "RAL 9003": colorDestino = RGB(236, 236, 231)
        Case "RAL 9004": colorDestino = RGB(43, 43, 44)
        Case "Naranja": colorDestino = RGB(201, 133, 12)
        Case "Amarillo": colorDestino = RGB(235, 198, 21)
    End Select
    
    ' Recorrer el rango y cambiar solo los colores espec�ficos
    For Each celda In ws.Range("BW57:MY155")
        Select Case valorColor
            Case "RAL 7035"
                If celda.Interior.Color = RGB(181, 176, 161) Or _
                   celda.Interior.Color = RGB(43, 43, 44) Or _
                   celda.Interior.Color = RGB(201, 133, 12) Or _
                   celda.Interior.Color = RGB(235, 198, 21) Or _
                   celda.Interior.Color = RGB(181, 184, 177) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Or _
                   celda.Interior.Color = RGB(236, 236, 231) Then
                    celda.Interior.Color = RGB(197, 199, 196)
                End If
            Case "RAL 7032"
                If celda.Interior.Color = RGB(197, 199, 196) Or _
                   celda.Interior.Color = RGB(43, 43, 44) Or _
                   celda.Interior.Color = RGB(201, 133, 12) Or _
                   celda.Interior.Color = RGB(235, 198, 21) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Or _
                   celda.Interior.Color = RGB(236, 236, 231) Then
                    celda.Interior.Color = RGB(181, 176, 161)
                End If
            Case "RAL 9003"
                If celda.Interior.Color = RGB(197, 199, 196) Or _
                   celda.Interior.Color = RGB(181, 176, 161) Or _
                   celda.Interior.Color = RGB(43, 43, 44) Or _
                   celda.Interior.Color = RGB(201, 133, 12) Or _
                   celda.Interior.Color = RGB(235, 198, 21) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Then
                    celda.Interior.Color = RGB(236, 236, 231)
                End If
            Case "RAL 9004"
                If celda.Interior.Color = RGB(197, 199, 196) Or _
                   celda.Interior.Color = RGB(181, 176, 161) Or _
                   celda.Interior.Color = RGB(201, 133, 12) Or _
                   celda.Interior.Color = RGB(235, 198, 21) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Or _
                   celda.Interior.Color = RGB(236, 236, 231) Then
                    celda.Interior.Color = RGB(43, 43, 44)
                End If
            Case "Naranja"
                If celda.Interior.Color = RGB(197, 199, 196) Or _
                   celda.Interior.Color = RGB(181, 176, 161) Or _
                   celda.Interior.Color = RGB(43, 43, 44) Or _
                   celda.Interior.Color = RGB(235, 198, 21) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Or _
                   celda.Interior.Color = RGB(236, 236, 231) Then
                    celda.Interior.Color = RGB(201, 133, 12)
                End If
            Case "Amarillo"
                If celda.Interior.Color = RGB(197, 199, 196) Or _
                   celda.Interior.Color = RGB(181, 176, 161) Or _
                   celda.Interior.Color = RGB(43, 43, 44) Or _
                   celda.Interior.Color = RGB(201, 133, 12) Or _
                   celda.Interior.Color = RGB(244, 244, 244) Or _
                   celda.Interior.Color = RGB(236, 236, 231) Then
                    celda.Interior.Color = RGB(235, 198, 21)
                End If
        End Select
    Next celda
    
    MsgBox "Proceso Finalizado con Exito", vbInformation, "Cambio de Color"
End Sub

