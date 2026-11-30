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
                    .additem "200700X200" 
                case "1200"
                    .additem "1200"
                Case "1300"
                    .additem "200700X400" 
                    .additem "400700X200" 
            end select
        end with
    end Sub 


Public Sub Worksheet_Activate()
    Extraer_datos
    'macros ocultar todos los menus
    'With  Me.OleObjects("TipoUF").Object
      '  .Clear
      '  .additem ""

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
    dato2 = Me.OleObjects("AnchoENV").Object.Value
    ResultadoENV= "EFM_" & dato1 & "X" & dato2
    MoverBloque ResultadoENV,"ENVOLVENTES", wsActual, celda
End sub
