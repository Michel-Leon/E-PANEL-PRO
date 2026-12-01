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
                case "NW4000","NSX160","NSX100X4","NSX250X4"
                    .AddItem "Vertical"
                case "NSX100","NSX250X2"
                    .AddItem "Horizontal"
                case "NSX630","NSX250","Acti9"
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
