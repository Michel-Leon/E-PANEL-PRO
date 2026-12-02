' Hoja dise�o
Public Altura as string
Public Ancho as string, AnchoLISAS as string
Public Profundidad as string
Public IP as string, Color as string 

'====ENVOLVENTES
    Private sub AnchoENV_change()
        dim Dato as string
        Dato = Me.OleObjects("AnchoENV").Object.Value
        with Me.OleObjects("AnchoENV2").Object
            .clear
            select case Dato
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
    end Sub 
'====ACCESORIOS
    Private sub ElementoACC_Change()
        dim Dato as string
        Dato = Me.OleObjects("ElementoACC").Object.Value
        with Me.OleObjects("VistaACC").Object
            .Clear
            select case Dato
                case "Cancamos"
                    .additem "Frontal"
                case "Angulo"
                    .additem "Frontal-700"
                    .additem "Frontal-900"
                    .additem "Frontal-1100"
                    .additem "Frontal-1200"
                case "Ventilacion"
                    .additem "Frontal-700"
                end select
        end with
    end Sub
'====UNIDADES
    Private sub Breaker_Change()
        dim Dato as string
        Dato = Me.OleObjects("Breaker").Object.Value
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
        With Me.OleObjects("OrientacionUF").Object
            .Clear
            Select case Dato
                case "NW4000","NSX160","NSX100X4","NSX250X4","Acti9"
                    .AddItem "Vertical"
                case "NSX100","NSX250X2"
                    .AddItem "Horizontal"
                case "NSX630","NSX250"
                    .AddItem "Horizontal"
                    .AddItem "Vertical"
            end select
        end with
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
        With Me.OleObjects("AdicionalUF").Object
                .Clear
                Select case Dato
                    case "Acti9","NSX250X4","NSX100X4","NSX160", _
                        "NSX250X2"
                        .additem "NA"
                    case "NSX100"
                        .additem "DPS"
                    Case "NW4000","NSX630","NSX250"
                        .additem "NA"
                        .additem "PM"
                end select
        end with
        With Me.OleObjects("OperacionUF").Object
            .Clear
            Select case Dato
                case "Acti9","NSX100","NSX100X4","NSX250","NSX630","NW4000"
                    .AddItem "Totalizador"
                    .AddItem "Carga"
                case else
                    .AddItem "Carga"
            end select
        end with
    end Sub
'===RESERVAS
    Private sub TipoRNE_Change()
        dim Dato as string
        Dato = Me.OleObjects("TipoRNE").Object.Value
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
    end Sub
'===ARRANQUE
    Private sub EquipoPR_Change()
        dim Dato as string
        Dato = Me.OleObjects("EquipoPR").Object.Value
        With Me.OLEObjects("PotenciaARR").Object
            .Clear
            Select Case Dato
                Case "AD","GV2L"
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
        With Me.OleObjects("OrientacionARR").Object
            .Clear
            Select Case Dato
                Case "AD","GV2L"
                    .AddItem "Horizontal"
                Case "ATS480","ATV630"
                    .AddItem "Vertical"
            End Select
        End With
    end sub
    Private sub PotenciaARR_Change()
        dim Dato as string, Dato2 as string
        Dato = Me.OleObjects("EquipoPR").Object.Value
        Dato2 = Me.OleObjects("PotenciaARR").Object.Value
        With Me.OleObjects("PilotosARR").Object
            .Clear
            Select Case Dato
                Case "AD"
                    .AddItem "NA"
                case "GV2L"
                    .AddItem "Pilotos X3"
                Case "ATS480"
                    .AddItem "Pilotos X6"
                case "ATV630"
                    If Dato2 = "NA" Then 
                        .AddItem "Pilotos X9"
                    else
                        .AddItem "Pilotos X6"
                    end if
            End Select
        End With
        With Me.OleObjects("Equipo2ARR").Object
            .Clear
            Select Case Dato
                Case "AD","GV2L"
                    .AddItem "NA"
                Case "ATS480"
                    select case  Dato2 
                        case "15kW" 
                            .AddItem "GV2"
                        case "22kW","55kW"
                            .AddItem "GV4"
                        case "75kW"
                            .AddItem "NSX160"
                        case "90kW","110kW","NA"
                            .AddItem "NSX250"
                        Case "160kW"
                            .AddItem "NSX400"
                        Case "250kW"
                            .AddItem "NSX630"
                    end select
                case "ATV630"
                    select case  Dato2
                        CASE "5.5kW"
                            .AddItem "GV2"
                            .AddItem "GV4"
                        CASE "11kW"
                            .AddItem "GV2"
                        CASE "45kW"
                            .AddItem "GV2"
                            .AddItem "GV3"
                            .AddItem "GV4"
                            .AddItem "NSX100"
                            .AddItem "NSX160"
                            .AddItem "NSX250"
                            .AddItem "NSX400"
                        CASE "22kW"
                            .AddItem "GV3"
                            .AddItem "GV4"
                        CASE "NA"
                            .AddItem "NSX250"
                    end select
            End Select
        End With
        With Me.OleObjects("AdicionalARR").Object
            .Clear
            If Dato2 = "NA" And (Dato = "ATS480" Or Dato = "ATV630") Then
                .AddItem "PM"
            Else
                .AddItem "NA"
            End If
        End With
    end Sub
'====CONTROL
    Private sub EquipoCTR_Change()
        dim Dato as string
        Dato = Me.OleObjects("EquipoCTR").Object.Value
        With Me.OLEObjects("PilotosCTR").Object
            .Clear
            Select Case Dato
                Case "AGC150"
                    .AddItem "Pilotos X6"
                Case "RELE_GE850"
                    .AddItem "NA"
            End Select
        End With
        with Me.OLEObjects("UnidadesCTR").Object
            .Clear
            Select Case Dato
                Case "AGC150"
                    .AddItem "9u"
                    .AddItem "20u"
                Case "RELE_GE850"
                    .AddItem "20u"
            End Select
        End With
    end sub
    private sub UnidadesCTR_Change()
        dim Dato as string
        Dato = Me.OleObjects("UnidadesCTR").Object.Value
        With Me.OLEObjects("AdicionalCTR").Object
            .Clear
            Select Case Dato
                Case "9u"
                    .AddItem "PE"
                Case "20u"
                If Me.OleObjects("EquipoCTR").Object.Value = "AGC150" Then
                    .AddItem "PE"
                Else
                    .AddItem "NA"
                end if
            End Select
        End With
    end sub
Public Sub Worksheet_Activate()
    Extraer_datos
    '=============== ACCESORIOS METALMECANICOS
        With  Me.OleObjects("ElementoACC").Object
            .Clear
            .additem "Cancamos"
            .additem "Angulo"
            .additem "Ventilacion"
        End With
    '=============== UNIDADES FUNCIONALES
        With Me.OleObjects("Breaker").Object
            .Clear
            .additem "Acti9"
            .additem "NW4000"
            .additem "NSX630"
            .additem "NSX250"
            .additem "NSX100"
            .additem "NSX160"
            .additem "NSX250X2"
            .additem "NSX100X4"
            .additem "NSX250X4"
        End With
    '===============UNIDADES LISAS
        With Me.OleObjects("AnchoLSS").Object
            .Clear
            .additem "700"
            '.additem "900"
            '.additem "1100"
            '.additem "1200"
            '.additem "1300"
        End With
        With Me.OleObjects("UnidadesLSS").Object
            .Clear
            .additem "1u"
            .additem "2u"
            .additem "3u"
            .additem "4u"
            .additem "5u"
            .additem "6u"   
            .additem "7u"
            .additem "8u"
            .additem "9u"
            .additem "10u"
            .additem "11u"
            .additem "12u"
            .additem "13u"
            .additem "14u"
            .additem "15u"
            .additem "16u"
            .additem "17u"
            .additem "18u"
            .additem "19u"
            .additem "20u"
            .additem "21u"
            .additem "22u"
            .additem "23u"
            .additem "24u"
        End With
    '==============RESERVAS
        With Me.oleobjects("TipoRNE").Object
            .Clear
            .AddItem "Reserva no equipada"
            .AddItem "Reserva arranque directo"
        End With
        With Me.OleObjects("AnchoRNE").Object
            .Clear
            .additem "700"
            '.additem "900"
            '.additem "1100"
            '.additem "1200"
            '.additem "1300"
        End With
    '==============ARRANQUE
        With Me.OleObjects("EquipoPR").Object
            .Clear
            .additem "AD"
            .additem "GV2L"
            .additem "ATS480"
            .additem "ATV630"
        End With
        With Me.OleObjects("ModoARR").Object
            .Clear
            .additem "Fijo"
        End With
        with Me.OleObjects("AnchoARR").Object
            .Clear
            .additem "700"
        End With
    '==============CONTROL
        With Me.OleObjects("EquipoCTR").Object
            .Clear
            .additem "AGC150"
            .additem "RELE_GE850"
        End With
    
end sub 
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
Public sub Extraer_datos()
    ' EXTRAER DATOS DE DIMENSIONES
    Altura = CStr(Me.Range("A1").Value)
    Ancho = CStr(Me.Range("A2").Value)
    IP = CStr(Me.Range("A4").Value)
    AnchoLISAS= CStr(Me.Range("A5").Value)
    LlenarCombo Me.OLEObjects("AlturaENV").Object, Altura
    LlenarCombo Me.OLEObjects("AnchoENV").Object, Ancho
    'msgbox MenuUnidades
End Sub
Public sub Buscar_Envolventes()
    '========================
        celda = "NS87"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisWorkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("AlturaENV").Object.Value
    dato2 = Me.OleObjects("AnchoENV2").Object.Value
    ResultadoENV= "ENVD_" &  dato2
    'MSgbox "ResultadoENV: " & ResultadoENV 
    MoverBloque ResultadoENV,"ENVOLVENTES", wsActual, celda
End sub
Public sub Buscar_Accesorios()
    '========================
        celda = "NS87"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("ElementoACC").Object.Value
    dato2 = Me.OleObjects("VistaACC").Object.Value
    select case dato2
        case "Frontal"
            dato2 = "Fro"
        case "Frontal-700"
            dato2 = "FroX700"
        case "Frontal-900"
            dato2 = "FroX900"
        case "Frontal-1100"
            dato2 = "FroX1100"
        case "Frontal-1200"
            dato2 = "FroX1200"
    end select
    ResultadoACC= "ACC_" &  dato1 & "X" & dato2
    'MSgbox "ResultadoACC: " & ResultadoACC 
    MoverBloque ResultadoACC,"Accesorios MTM", wsActual, celda
End sub
Public sub Buscar_Unidades()
    '========================
        celda = "NR126"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string, dato3 as string, dato4 as string, dato5 as string, dato6 as string, dato7 as string
    dato1 = Me.OleObjects("Breaker").Object.Value
    dato2 = Me.OleObjects("MandoUF").Object.Value
    Select Case dato2
        Case "Mando Prolongado"
            dato2 = "MP"
        Case "Mando Motorizado"
            dato2 = "MM"
        Case "Toogle"
            dato2 = "To"
    End Select
    dato3 = Me.OleObjects("ModoUF").Object.Value
    select case dato3
        case "Fijo"
            dato3 = "Fij"
        case "Extraible"
            dato3 = "Ext"
        case "Plug-in"
            dato3 = "Plu"
    end select
    dato4 = Me.OleObjects("OrientacionUF").Object.Value
    select case dato4
        case "Horizontal"
            dato4 = "H"
        case "Vertical"
            dato4 = "V"
    end select
    dato5 = Me.OleObjects("PilotosUF").Object.Value
    select case dato5
        case "NA"
            dato5 = "NA"
        case "Pilotos X2"
            dato5 = "P2"
        case "Pilotos X3"
            dato5 = "P3"
        case "Pilotos X6"
            dato5 = "P6"
        case "Pilotos X9"
            dato5 = "P9"
        case "Pilotos X10"
            dato5 = "P10"
    end select
    dato6 = Me.OleObjects("AdicionalUF").Object.Value 
    dato7 = Me.OleObjects("OperacionUF").Object.Value
    Select case dato7
        case "Carga"
            dato7 = "cg"
        case "Totalizador"
            dato7 = "tl"
    end select
    
    ResultadoUF= "DUF_700" & "X" & dato1 & dato2 & dato4 & dato3 & "X" & dato5 & "X" & dato6 & "X" & dato7 
    'MSgbox "ResultadoUF: " & ResultadoUF 
    MoverBloque ResultadoUF,"uf", wsActual, celda
End sub
Public sub Buscar_UnidadesLisas()
    '========================
        celda = "NR126"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string
    dato1 = Me.OleObjects("AnchoLSS").Object.Value
    dato2 = Me.OleObjects("UnidadesLSS").Object.Value
    ResultadoLSS= "DL_" &  dato1 & "X" & dato2
    'MSgbox "ResultadoLSS: " & ResultadoLSS 
    MoverBloque ResultadoLSS,"Lisas", wsActual, celda
End sub
public sub Buscar_Reservas()
    '========================
        celda = "NR126"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string,dato3 as string
    dato1 = Me.OleObjects("TipoRNE").Object.Value
    dato2 = Me.OleObjects("AnchoRNE").Object.Value
    dato3 = Me.OleObjects("UnidadesRNE").Object.Value
    select case dato1
        case "Reserva no equipada"
            dato1 = "R_"
        case "Reserva arranque directo"
            dato1 = "RAD_"
    end select
    ResultadoRNE= "D" &  dato1 & dato2 & "X" & dato3
    'MSgbox "ResultadoRNE: " & ResultadoRNE 
    MoverBloque ResultadoRNE,"Lisas", wsActual, celda
End sub
Public sub Buscar_Arranque()
    '========================
        celda = "NR126"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string,dato3 as string,dato4 as string,dato5 as string,dato6 as string,dato7 as string,dato8 as string
    dato1 = Me.OleObjects("AnchoARR").Object.Value
    dato2 = Me.OleObjects("EquipoPR").Object.Value
    dato3 = Me.OleObjects("PotenciaARR").Object.Value
    dato4 = Me.OleObjects("OrientacionARR").Object.Value
    select case dato4
        case "Horizontal"
            dato4 = "H"
        case "Vertical"
            dato4 = "V"
    end select
    dato5 = Me.OleObjects("ModoARR").Object.Value
    Select case dato5
        case "Fijo"
            dato5 = "Fij"
    end select
    dato6 = Me.OleObjects("PilotosARR").Object.Value
    select case dato6
        case "NA"
            dato6 = "NA"
        case "Pilotos X3"
            dato6 = "P3"
        case "Pilotos X6"
            dato6 = "P6"
        case "Pilotos X9"
            dato6 = "P9"
    end select
    dato7 = Me.OleObjects("Equipo2ARR").Object.Value
    dato8 = Me.OleObjects("AdicionalARR").Object.Value

    ResultadoARR= "DAR_" &  dato1 & "X" & dato2 & "X" & dato3 & "_" & dato4  & dato5 & "X" & dato6 & "X" & dato7 & "X" & dato8
    'MSgbox "ResultadoARR: " & ResultadoARR
    MoverBloque ResultadoARR,"Arranque", wsActual, celda
End sub
public sub Buscar_Control()
    '========================
        celda = "NR126"
        thisWorkbook.Sheets("E-Concept").Range("NP82:QJ182").Clear
        Set wsActual = thisworkbook.Sheets("E-Concept")
    '========================
    dim dato1 as string, dato2 as string,dato3 as string,dato4 as string
    dato1 = Me.OleObjects("EquipoCTR").Object.Value
    dato2 = Me.OleObjects("PilotosCTR").Object.Value
    dato3 = Me.OleObjects("UnidadesCTR").Object.Value
    dato4 = Me.OleObjects("AdicionalCTR").Object.Value

    select case dato2
        case "NA"
            dato2 = "NA"
        case "Pilotos X6"
            dato2 = "P6"
    end select
    select case dato3
        case "9u"
            dato3 = "9u"
        case "20u"
            dato3 = "20u"
    end select
    select case dato4
        case "PE"
            dato4 = "PE"
    end select
    ResultadoCTR= "DC_700X" &  dato1 & "X" & dato2 & "X" & dato3 & "X" & dato4
    'MSgbox "ResultadoCTR: " & ResultadoCTR 
    MoverBloque ResultadoCTR,"Control", wsActual, celda
End sub