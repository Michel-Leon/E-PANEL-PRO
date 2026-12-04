' Hoja dise?o
Public Altura As String
Public Ancho As String, AnchoLISAS As String
Public Profundidad As String
Public IP As String, Color As String

'====ENVOLVENTES
    Private Sub AnchoENV_change()
        Dim Dato As String
        Dato = Me.OLEObjects("AnchoENV").Object.Value
        With Me.OLEObjects("AnchoENV2").Object
            .Clear
            Select Case Dato
                Case "700"
                    .AddItem "700"
                Case "900"
                    .AddItem "700X200"
                    .AddItem "200X700"
                Case "1100"
                    .AddItem "700X400"
                    .AddItem "400X700"
                    .AddItem "200X700X200"
                Case "1200"
                    .AddItem "1200"
                Case "1300"
                    .AddItem "200X700X400"
                    .AddItem "400X700X200"
            End Select
        End With
    End Sub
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
'====UNIDADES
    Private Sub Breaker_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("Breaker").Object.Value
        With Me.OLEObjects("MandoUF").Object
            .Clear
            Select Case Dato
                Case "Acti9", "NSX160", "NSX250X4"
                    .AddItem "Mando Prolongado"
                Case "NSX250"
                    .AddItem "Mando Prolongado"
                    .AddItem "Mando Motorizado"
                Case "NSX250X2", "NSX100X4"
                    .AddItem "Toogle"
                Case "NSX630"
                    .AddItem "Mando Prolongado"
                    .AddItem "Mando Motorizado"
                    .AddItem "Toogle"
                Case "NW4000"
                    .AddItem "Mando Motorizado"
                Case "NSX100"
                    .AddItem "Mando Prolongado"
                    .AddItem "Toogle"
            End Select
        End With
        With Me.OLEObjects("ModoUF").Object
            .Clear
            Select Case Dato
                Case "NSX250X2"
                    .AddItem "Extraible"
                Case "NW4000"
                    .AddItem "Fijo"
                    .AddItem "Extraible"
                Case "NSX630", "NSX250"
                    .AddItem "Fijo"
                    .AddItem "Extraible"
                    .AddItem "Plug-in"
                Case "Acti9", "NSX100", "NSX160", "NSX100X4"
                    .AddItem "Fijo"
                Case "NSX250X4"
                    .AddItem "Fijo"
                    .AddItem "Plug-in"
            End Select
        End With
        With Me.OLEObjects("OrientacionUF").Object
            .Clear
            Select Case Dato
                Case "NW4000", "NSX160", "NSX100X4", "NSX250X4", "Acti9"
                    .AddItem "Vertical"
                Case "NSX100", "NSX250X2"
                    .AddItem "Horizontal"
                Case "NSX630", "NSX250"
                    .AddItem "Horizontal"
                    .AddItem "Vertical"
            End Select
        End With
        With Me.OLEObjects("PilotosUF").Object
            .Clear
            Select Case Dato
                Case "Acti9", "NSX100", "NSX100X4", "NSX160", "NSX250X2", "NSX250X4"
                    .AddItem "NA"
                Case "NSX630"
                    .AddItem "NA"
                    .AddItem "Pilotos X2"
                    .AddItem "Pilotos X3"
                    .AddItem "Pilotos X6"
                    .AddItem "Pilotos X10"
                Case "NSX250"
                    .AddItem "NA"
                    .AddItem "Pilotos X3"
                    .AddItem "Pilotos X6"
                Case "NW4000"
                    .AddItem "NA"
                    .AddItem "Pilotos X3"
                    .AddItem "Pilotos X6"
                    .AddItem "Pilotos X9"
            End Select
        End With
        With Me.OLEObjects("AdicionalUF").Object
                .Clear
                Select Case Dato
                    Case "Acti9", "NSX250X4", "NSX100X4", "NSX160", _
                        "NSX250X2"
                        .AddItem "NA"
                    Case "NSX100"
                        .AddItem "DPS"
                    Case "NW4000", "NSX630", "NSX250"
                        .AddItem "NA"
                        .AddItem "PM"
                End Select
        End With
        With Me.OLEObjects("OperacionUF").Object
            .Clear
            Select Case Dato
                Case "Acti9", "NSX100", "NSX100X4", "NSX250", "NSX630", "NW4000"
                    .AddItem "Totalizador"
                    .AddItem "Carga"
                Case Else
                    .AddItem "Carga"
            End Select
        End With
    End Sub
'===RESERVAS
    Private Sub TipoRNE_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("TipoRNE").Object.Value
        With Me.OLEObjects("UnidadesRNE").Object
            .Clear
            Select Case Dato
                Case "Reserva no equipada"
                    .AddItem "3u"
                    .AddItem "4u"
                Case "Reserva arranque directo"
                    .AddItem "2u"
            End Select
        End With
    End Sub
'===ARRANQUE
    Private Sub EquipoPR_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("EquipoPR").Object.Value
        With Me.OLEObjects("PotenciaARR").Object
            .Clear
            Select Case Dato
                Case "AD", "GV2L"
                    .AddItem "NA"
                Case "ATS480"
                    .AddItem "15kW"
                    .AddItem "22kW"
                    .AddItem "55kW"
                    .AddItem "75kW"
                    .AddItem "90kW"
                    .AddItem "110kW"
                    .AddItem "160kW"
                    .AddItem "250kW"
                    .AddItem "NA"
                Case "ATV630"
                    .AddItem "5.5kW"
                    .AddItem "11kW"
                    .AddItem "22kW"
                    .AddItem "45kW"
                    .AddItem "NA"
            End Select
        End With
        With Me.OLEObjects("OrientacionARR").Object
            .Clear
            Select Case Dato
                Case "AD", "GV2L"
                    .AddItem "Horizontal"
                Case "ATS480", "ATV630"
                    .AddItem "Vertical"
            End Select
        End With
    End Sub
    Private Sub PotenciaARR_Change()
        Dim Dato As String, dato2 As String
        Dato = Me.OLEObjects("EquipoPR").Object.Value
        dato2 = Me.OLEObjects("PotenciaARR").Object.Value
        With Me.OLEObjects("PilotosARR").Object
            .Clear
            Select Case Dato
                Case "AD"
                    .AddItem "NA"
                Case "GV2L"
                    .AddItem "Pilotos X3"
                Case "ATS480"
                    .AddItem "Pilotos X6"
                Case "ATV630"
                    If dato2 = "NA" Then
                        .AddItem "Pilotos X9"
                    Else
                        .AddItem "Pilotos X6"
                    End If
            End Select
        End With
        With Me.OLEObjects("Equipo2ARR").Object
            .Clear
            Select Case Dato
                Case "AD", "GV2L"
                    .AddItem "NA"
                Case "ATS480"
                    Select Case dato2
                        Case "15kW"
                            .AddItem "GV2"
                        Case "22kW", "55kW"
                            .AddItem "GV4"
                        Case "75kW"
                            .AddItem "NSX160"
                        Case "90kW", "110kW", "NA"
                            .AddItem "NSX250"
                        Case "160kW"
                            .AddItem "NSX400"
                        Case "250kW"
                            .AddItem "NSX630"
                    End Select
                Case "ATV630"
                    Select Case dato2
                        Case "5.5kW"
                            .AddItem "GV2"
                            .AddItem "GV4"
                        Case "11kW"
                            .AddItem "GV2"
                        Case "45kW"
                            .AddItem "GV2"
                            .AddItem "GV3"
                            .AddItem "GV4"
                            .AddItem "NSX100"
                            .AddItem "NSX160"
                            .AddItem "NSX250"
                            .AddItem "NSX400"
                        Case "22kW"
                            .AddItem "GV3"
                            .AddItem "GV4"
                        Case "NA"
                            .AddItem "NSX250"
                    End Select
            End Select
        End With
        With Me.OLEObjects("AdicionalARR").Object
            .Clear
            If dato2 = "NA" And (Dato = "ATS480" Or Dato = "ATV630") Then
                .AddItem "PM"
            Else
                .AddItem "NA"
            End If
        End With
    End Sub
'====CONTROL
    Private Sub EquipoCTR_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("EquipoCTR").Object.Value
        With Me.OLEObjects("PilotosCTR").Object
            .Clear
            Select Case Dato
                Case "AGC150"
                    .AddItem "Pilotos X6"
                Case "RELE_GE850"
                    .AddItem "NA"
            End Select
        End With
        With Me.OLEObjects("UnidadesCTR").Object
            .Clear
            Select Case Dato
                Case "AGC150"
                    .AddItem "9u"
                    .AddItem "20u"
                Case "RELE_GE850"
                    .AddItem "20u"
            End Select
        End With
    End Sub
    Private Sub UnidadesCTR_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("UnidadesCTR").Object.Value
        With Me.OLEObjects("AdicionalCTR").Object
            .Clear
            Select Case Dato
                Case "9u"
                    .AddItem "PE"
                Case "20u"
                If Me.OLEObjects("EquipoCTR").Object.Value = "AGC150" Then
                    .AddItem "PE"
                Else
                    .AddItem "NA"
                End If
            End Select
        End With
    End Sub
'====BARRAJE
    Private Sub OrientacionBRR_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("OrientacionBRR").Object.Value
        With Me.OLEObjects("AmperajeBRR").Object
            .Clear
            Select Case Dato
                Case "Horizontal Bus Bar"
                    .AddItem "3200A"
                    .AddItem "4000A"
                    .AddItem "6300A"
                Case "Vertical Bus Bar"
                    .AddItem "3200A"
            End Select
        End With
    End Sub
'====TRANSFERENCIA
    Private Sub EquipoTRF_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("EquipoTRF").Object.Value
        With Me.OLEObjects("MandoTRF").Object
            .Clear
            Select Case Dato
                Case "ATS480"
                    .AddItem "NA"
                Case "NSX630"
                    .AddItem "Mando Motorizado"
            End Select
        End With
        With Me.OLEObjects("OrientacionTRF").Object
            .Clear
            Select Case Dato
                Case "ATS480"
                    .AddItem "Vertical"
                Case "NSX630"
                    .AddItem "Horizontal"
            End Select
        End With
        With Me.OLEObjects("PilotosTRF").Object
            .Clear
            Select Case Dato
                Case "ATS480"
                    .AddItem "NA"
                Case "NSX630"
                    .AddItem "NA"
                    .AddItem "Pilotos X6"
                    .AddItem "Pilotos X12"
            End Select
        End With
        With Me.OLEObjects("UnidadesTRF").Object
            .Clear
            Select Case Dato
                Case "ATS480"
                    .AddItem "9u"
                    .AddItem "18u"
                Case "NSX630"
                    .AddItem "12u"
            End Select
        End With
    End Sub
    Private Sub PilotosTRF_Change()
        Dim Dato As String
        Dato = Me.OLEObjects("PilotosTRF").Object.Value
        With Me.OLEObjects("AdicionalTRF").Object
            .Clear
            Select Case Dato
                Case "NA"
                    .AddItem "NA"
                Case "Pilotos X6", "Pilotos X12"
                    .AddItem "NA"
                    .AddItem "PM"
                    .AddItem "PMX2"
            End Select
        End With
    End Sub
Public Sub Worksheet_Activate()
    Extraer_datos
    Cerrar_Todos_Menus
    '=============== ACCESORIOS METALMECANICOS
        With Me.OLEObjects("ElementoACC").Object
            .Clear
            .AddItem "Cancamos"
            .AddItem "Angulo"
            .AddItem "Ventilacion"
        End With
    '=============== UNIDADES FUNCIONALES
        With Me.OLEObjects("Breaker").Object
            .Clear
            .AddItem "Acti9"
            .AddItem "NW4000"
            .AddItem "NSX630"
            .AddItem "NSX250"
            .AddItem "NSX100"
            .AddItem "NSX160"
            .AddItem "NSX250X2"
            .AddItem "NSX100X4"
            .AddItem "NSX250X4"
        End With
    '===============UNIDADES LISAS
        With Me.OLEObjects("AnchoLSS").Object
            .Clear
            .AddItem "700"
            '.additem "900"
            '.additem "1100"
            '.additem "1200"
            '.additem "1300"
        End With
        With Me.OLEObjects("UnidadesLSS").Object
            .Clear
            .AddItem "1u"
            .AddItem "2u"
            .AddItem "3u"
            .AddItem "4u"
            .AddItem "5u"
            .AddItem "6u"
            .AddItem "7u"
            .AddItem "8u"
            .AddItem "9u"
            .AddItem "10u"
            .AddItem "11u"
            .AddItem "12u"
            .AddItem "13u"
            .AddItem "14u"
            .AddItem "15u"
            .AddItem "16u"
            .AddItem "17u"
            .AddItem "18u"
            .AddItem "19u"
            .AddItem "20u"
            .AddItem "21u"
            .AddItem "22u"
            .AddItem "23u"
            .AddItem "24u"
        End With
    '==============RESERVAS
        With Me.OLEObjects("TipoRNE").Object
            .Clear
            .AddItem "Reserva no equipada"
            .AddItem "Reserva arranque directo"
        End With
        With Me.OLEObjects("AnchoRNE").Object
            .Clear
            .AddItem "700"
            '.additem "900"
            '.additem "1100"
            '.additem "1200"
            '.additem "1300"
        End With
    '==============ARRANQUE
        With Me.OLEObjects("EquipoPR").Object
            .Clear
            .AddItem "AD"
            .AddItem "GV2L"
            .AddItem "ATS480"
            .AddItem "ATV630"
        End With
        With Me.OLEObjects("ModoARR").Object
            .Clear
            .AddItem "Fijo"
        End With
        With Me.OLEObjects("AnchoARR").Object
            .Clear
            .AddItem "700"
        End With
    '==============CONTROL
        With Me.OLEObjects("EquipoCTR").Object
            .Clear
            .AddItem "AGC150"
            .AddItem "RELE_GE850"
        End With
    '=============BARRAJE
        With Me.OLEObjects("OrientacionBRR").Object
            .Clear
            .AddItem "Horizontal Bus Bar"
            .AddItem "Vertical Bus Bar"
        End With
    '============TRANSFERENCIA
        With Me.OLEObjects("EquipoTRF").Object
            .Clear
            .AddItem "ATS480"
            .AddItem "NSX630"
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
    AnchoLISAS = CStr(Me.Range("A5").Value)
    LlenarCombo Me.OLEObjects("AlturaENV").Object, Altura
    LlenarCombo Me.OLEObjects("AnchoENV").Object, Ancho
    'msgbox MenuUnidades
End Sub
Public Sub Buscar_Envolventes()
    '========================
        celda = "NS87"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String
    dato1 = Me.OLEObjects("AlturaENV").Object.Value
    dato2 = Me.OLEObjects("AnchoENV2").Object.Value
    ResultadoENV = "ENVD_" & dato2
    'MSgbox "ResultadoENV: " & ResultadoENV
    MoverBloque ResultadoENV, "ENVOLVENTES", wsActual, celda
End Sub
Public Sub Buscar_Accesorios()
    '========================
        celda = "NS87"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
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
Public Sub Buscar_Unidades()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String, dato5 As String, dato6 As String, dato7 As String
    dato1 = Me.OLEObjects("Breaker").Object.Value
    dato2 = Me.OLEObjects("MandoUF").Object.Value
    Select Case dato2
        Case "Mando Prolongado"
            dato2 = "MP"
        Case "Mando Motorizado"
            dato2 = "MM"
        Case "Toogle"
            dato2 = "To"
    End Select
    dato3 = Me.OLEObjects("ModoUF").Object.Value
    Select Case dato3
        Case "Fijo"
            dato3 = "Fij"
        Case "Extraible"
            dato3 = "Ext"
        Case "Plug-in"
            dato3 = "Plu"
    End Select
    dato4 = Me.OLEObjects("OrientacionUF").Object.Value
    Select Case dato4
        Case "Horizontal"
            dato4 = "H"
        Case "Vertical"
            dato4 = "V"
    End Select
    dato5 = Me.OLEObjects("PilotosUF").Object.Value
    Select Case dato5
        Case "NA"
            dato5 = "NA"
        Case "Pilotos X2"
            dato5 = "P2"
        Case "Pilotos X3"
            dato5 = "P3"
        Case "Pilotos X6"
            dato5 = "P6"
        Case "Pilotos X9"
            dato5 = "P9"
        Case "Pilotos X10"
            dato5 = "P10"
    End Select
    dato6 = Me.OLEObjects("AdicionalUF").Object.Value
    dato7 = Me.OLEObjects("OperacionUF").Object.Value
    Select Case dato7
        Case "Carga"
            dato7 = "cg"
        Case "Totalizador"
            dato7 = "tl"
    End Select
    
    ResultadoUF = "DUF_700" & "X" & dato1 & dato2 & dato4 & dato3 & "X" & dato5 & "X" & dato6 & "X" & dato7
    'MSgbox "ResultadoUF: " & ResultadoUF
    MoverBloque ResultadoUF, "uf", wsActual, celda
End Sub
Public Sub Buscar_UnidadesLisas()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String
    dato1 = Me.OLEObjects("AnchoLSS").Object.Value
    dato2 = Me.OLEObjects("UnidadesLSS").Object.Value
    ResultadoLSS = "DL_" & dato1 & "X" & dato2
    'MSgbox "ResultadoLSS: " & ResultadoLSS
    MoverBloque ResultadoLSS, "Lisas", wsActual, celda
End Sub
Public Sub Buscar_Reservas()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String
    dato1 = Me.OLEObjects("TipoRNE").Object.Value
    dato2 = Me.OLEObjects("AnchoRNE").Object.Value
    dato3 = Me.OLEObjects("UnidadesRNE").Object.Value
    Select Case dato1
        Case "Reserva no equipada"
            dato1 = "R_"
        Case "Reserva arranque directo"
            dato1 = "RAD_"
    End Select
    ResultadoRNE = "D" & dato1 & dato2 & "X" & dato3
    'MSgbox "ResultadoRNE: " & ResultadoRNE
    MoverBloque ResultadoRNE, "Lisas", wsActual, celda
End Sub
Public Sub Buscar_Arranque()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String, dato5 As String, dato6 As String, dato7 As String, dato8 As String
    dato1 = Me.OLEObjects("AnchoARR").Object.Value
    dato2 = Me.OLEObjects("EquipoPR").Object.Value
    dato3 = Me.OLEObjects("PotenciaARR").Object.Value
    dato4 = Me.OLEObjects("OrientacionARR").Object.Value
    Select Case dato4
        Case "Horizontal"
            dato4 = "H"
        Case "Vertical"
            dato4 = "V"
    End Select
    dato5 = Me.OLEObjects("ModoARR").Object.Value
    Select Case dato5
        Case "Fijo"
            dato5 = "Fij"
    End Select
    dato6 = Me.OLEObjects("PilotosARR").Object.Value
    Select Case dato6
        Case "NA"
            dato6 = "NA"
        Case "Pilotos X3"
            dato6 = "P3"
        Case "Pilotos X6"
            dato6 = "P6"
        Case "Pilotos X9"
            dato6 = "P9"
    End Select
    dato7 = Me.OLEObjects("Equipo2ARR").Object.Value
    dato8 = Me.OLEObjects("AdicionalARR").Object.Value

    ResultadoARR = "DAR_" & dato1 & "X" & dato2 & "X" & dato3 & "_" & dato4 & dato5 & "X" & dato6 & "X" & dato7 & "X" & dato8
    'MSgbox "ResultadoARR: " & ResultadoARR
    MoverBloque ResultadoARR, "Arranque", wsActual, celda
End Sub
Public Sub Buscar_Control()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String
    dato1 = Me.OLEObjects("EquipoCTR").Object.Value
    dato2 = Me.OLEObjects("PilotosCTR").Object.Value
    dato3 = Me.OLEObjects("UnidadesCTR").Object.Value
    dato4 = Me.OLEObjects("AdicionalCTR").Object.Value
    Select Case dato2
        Case "NA"
            dato2 = "NA"
        Case "Pilotos X6"
            dato2 = "P6"
    End Select
    Select Case dato3
        Case "9u"
            dato3 = "9u"
        Case "20u"
            dato3 = "20u"
    End Select
    Select Case dato4
        Case "PE"
            dato4 = "PE"
    End Select
    ResultadoCTR = "DC_700X" & dato1 & "X" & dato2 & "X" & dato3 & "X" & dato4
    'MSgbox "ResultadoCTR: " & ResultadoCTR
    MoverBloque ResultadoCTR, "Control", wsActual, celda
End Sub
Public Sub Buscar_Barraje()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String
    dato1 = Me.OLEObjects("OrientacionBRR").Object.Value
    dato2 = Me.OLEObjects("AmperajeBRR").Object.Value

    Select Case dato1
        Case "Horizontal Bus Bar"
            dato1 = "HBB"
        Case "Vertical Bus Bar"
            dato1 = "VBB"
    End Select
    ResultadoBRR = dato1 & "_" & dato2
    'MSgbox "ResultadoBRR: " & ResultadoBRR
    MoverBloque ResultadoBRR, "Barraje", wsActual, celda
End Sub
Public Sub Buscar_Transferencia()
    '========================
        celda = "NR126"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
    '========================
    Dim dato1 As String, dato2 As String, dato3 As String, dato4 As String, dato5 As String, dato6 As String
    dato1 = Me.OLEObjects("EquipoTRF").Object.Value
    dato2 = Me.OLEObjects("MandoTRF").Object.Value
    dato3 = Me.OLEObjects("OrientacionTRF").Object.Value
    Select Case dato3
        Case "Horizontal"
            dato3 = "H"
        Case "Vertical"
            dato3 = "V"
    End Select
    dato4 = Me.OLEObjects("PilotosTRF").Object.Value
    Select Case dato4
        Case "NA"
            dato4 = "NA"
        Case "Pilotos X6"
            dato4 = "P6"
        Case "Pilotos X12"
            dato4 = "P12"
    End Select
    dato5 = Me.OLEObjects("AdicionalTRF").Object.Value
    dato6 = Me.OLEObjects("UnidadesTRF").Object.Value
    ResultadoTRF = "ATSD_700X" & dato1 & dato2 & dato3 & "X" & dato4 & "X" & dato5 & dato6
    'MSgbox "ResultadoTRF: " & ResultadoTRF
    MoverBloque ResultadoTRF, "Transferencias", wsActual, celda
End Sub
Public Sub Buscar_Cotas()
    '========================
        celda = "NT82"
        ThisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = ThisWorkbook.Sheets("E-Concept")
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
            dato1 = "CP_600"
        Case "Profundidad: 1000"
            dato1 = "CP_1000"
        Case "Profundidad: 1200"
            dato1 = "CP_1200"
    End Select
    ResultadoCOT = dato1
    'MSgbox "ResultadoCOT: " & ResultadoCOT
    MoverBloque ResultadoCOT, "Cotas", wsActual, celda
End Sub
Public Sub Cambiodecolor() 'Vista frontal
    Dim ws As Worksheet
    Dim celda As Range
    Dim valorColor As String
    Dim colorDestino As Long
    
    ' Obtener el valor del color desde la portada
    valorColor = Me.OLEObjects("ColorConf").Object.Value
    Set ws = ThisWorkbook.Sheets("E-Concept")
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
    For Each celda In ws.Range("BZ57:MY155")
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

