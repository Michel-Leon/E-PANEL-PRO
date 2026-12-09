Attribute VB_Name = "M�dulo3"
Option Explicit   ' Obliga a declarar todas las variables (evita errores por nombres mal escritos)

' =====================================================================
' MODULO DE MENUS
' Controla los menus desplegables de la hoja (grupos de formas).
' Cada boton del menu principal llama a una macro "Abrir_Menu_..."
' que muestra/oculta su propio grupo y cierra los demas.
' =====================================================================

' ---------------------------------------------------------------------
' Lista con los nombres de TODOS los grupos de menu de la hoja,
' separados por "|". Los nombres deben coincidir exactamente con el
' nombre de la forma/grupo en Excel (ver "Panel de seleccion").
' Para agregar un menu nuevo, solo hay que anadir su nombre aqui
' y crear su macro "Abrir_Menu_..." mas abajo.
' ---------------------------------------------------------------------
Private Const MENUS As String = "Menu Envolventes|Menu Accesorios MTM|Menu Unidades Funcionales|Menu Unidades Lisas|Menu Reserva No equipada|Menu Arranque Motor|Unidades de Control|Menu Barraje|Menu Tranferencia|Menu Cotas|Menu Color|Menu Acometida"

' ---------------------------------------------------------------------
' Alternar_Menu
' Rutina comun que usan todas las macros de los botones.
'   - Si el menu indicado esta oculto, lo muestra.
'   - Si el menu indicado esta visible, lo oculta.
'   - En ambos casos oculta todos los demas menus, para que nunca
'     queden dos menus abiertos al mismo tiempo.
' Parametro:
'   nombreMenu -> nombre del grupo de formas que se quiere alternar.
' ---------------------------------------------------------------------
Private Sub Alternar_Menu(ByVal nombreMenu As String)
    Dim ws As Worksheet          ' Hoja donde estan los menus
    Dim shp As Shape             ' Grupo de formas del menu seleccionado
    Dim nombres() As String      ' Arreglo con los nombres de todos los menus
    Dim i As Long                ' Contador para recorrer los menus
    Dim mostrar As MsoTriState   ' Estado final del menu seleccionado (visible u oculto)

    ' Trabaja sobre la hoja que esta activa (donde se hizo clic en el boton)
    Set ws = ActiveSheet

    ' --- 1. Buscar el menu seleccionado --------------------------------
    ' Se desactivan los errores temporalmente: si la forma no existe,
    ' "shp" queda vacio (Nothing) en lugar de detener la macro.
    On Error Resume Next
    Set shp = ws.Shapes(nombreMenu)
    On Error GoTo 0              ' Se vuelven a activar los errores normales

    ' Si no se encontro la forma, se avisa al usuario y se sale
    If shp Is Nothing Then
        MsgBox "No se encontro el menu '" & nombreMenu & "' en la hoja " & ws.Name, vbExclamation
        Exit Sub
    End If

    ' --- 2. Calcular el nuevo estado del menu seleccionado -------------
    ' Se guarda ANTES de ocultar los demas, invirtiendo su estado actual:
    ' visible -> oculto, oculto -> visible.
    If shp.Visible = msoTrue Then
        mostrar = msoFalse
    Else
        mostrar = msoTrue
    End If

    ' --- 3. Ocultar todos los demas menus ------------------------------
    ' Convierte la lista MENUS en un arreglo y recorre cada nombre.
    nombres = Split(MENUS, "|")
    ' Si alguno de los menus no existe en la hoja, se ignora el error
    ' y se continua con el siguiente.
    On Error Resume Next
    For i = LBound(nombres) To UBound(nombres)
        ' Oculta todos excepto el menu seleccionado
        If nombres(i) <> nombreMenu Then ws.Shapes(nombres(i)).Visible = msoFalse
    Next i
    On Error GoTo 0

    ' --- 4. Aplicar el nuevo estado al menu seleccionado ---------------
    shp.Visible = mostrar
End Sub

' =====================================================================
' MACROS DE LOS BOTONES DEL MENU PRINCIPAL
' Cada una se asigna a su boton (clic derecho > Asignar macro) y solo
' llama a Alternar_Menu con el nombre del grupo que le corresponde.
' =====================================================================

' Boton "Envolventes" -> abre/cierra el grupo "Menu Envolventes"
Public Sub Abrir_Menu_Envolventes()
    Alternar_Menu "Menu Envolventes"
End Sub

' Boton "Accesorios MTM" -> abre/cierra el grupo "Menu Accesorios MTM"
' (se conserva el nombre original de la macro para no romper botones ya asignados)
Public Sub Abrir_Menu_AccesiriosMTM()
    Alternar_Menu "Menu Accesorios MTM"
End Sub

' Boton "Unidades Funcionales" -> abre/cierra "Menu Unidades Funcionales"
Public Sub Abrir_Menu_UnidadesFuncionales()
    Alternar_Menu "Menu Unidades Funcionales"
End Sub

' Boton "Unidades Lisas" -> abre/cierra "Menu Unidades Lisas"
Public Sub Abrir_Menu_UnidadesLisas()
    Alternar_Menu "Menu Unidades Lisas"
End Sub

' Boton "Reserva No Equipada" -> abre/cierra "Menu Reserva No equipada"
Public Sub Abrir_Menu_ReservaNoEquipada()
    Alternar_Menu "Menu Reserva No equipada"
End Sub

' Boton "Arranque Motor" -> abre/cierra "Menu Arranque Motor"
Public Sub Abrir_Menu_ArranqueMotor()
    Alternar_Menu "Menu Arranque Motor"
End Sub

' Boton "Unidades de Control" -> abre/cierra "Unidades de Control"
Public Sub Abrir_Menu_UnidadesControl()
    Alternar_Menu "Unidades de Control"
End Sub

' Boton "Barraje" -> abre/cierra "Menu Barraje"
Public Sub Abrir_Menu_Barraje()
    Alternar_Menu "Menu Barraje"
End Sub

' Boton "Transferencia" -> abre/cierra "Menu Tranferencia"
' (el nombre de la forma se escribe tal como esta en la hoja)
Public Sub Abrir_Menu_Transferencia()
    Alternar_Menu "Menu Tranferencia"
End Sub

' Boton "Cotas" -> abre/cierra "Menu Cotas"
Public Sub Abrir_Menu_Cotas()
    Alternar_Menu "Menu Cotas"
End Sub

' Boton "Color" -> abre/cierra "Menu Color"
Public Sub Abrir_Menu_Color()
    Alternar_Menu "Menu Color"
End Sub
' Boton "Acometida" -> abre/cierra "Menu Acometida"
Public Sub Abrir_Menu_Acometida()
    Alternar_Menu "Menu Acometida"
End Sub
' ---------------------------------------------------------------------
' Cerrar_Todos_Menus
' Oculta todos los menus de la lista MENUS. Util para un boton
' "Cerrar" o para dejar la hoja limpia al abrir el libro.
' ---------------------------------------------------------------------
Public Sub Cerrar_Todos_Menus()
    Dim nombres() As String      ' Arreglo con los nombres de todos los menus
    Dim i As Long                ' Contador para recorrer los menus

    ' Convierte la lista en arreglo
    nombres = Split(MENUS, "|")

    ' Oculta cada menu; si alguno no existe en la hoja, se ignora
    On Error Resume Next
    For i = LBound(nombres) To UBound(nombres)
        ActiveSheet.Shapes(nombres(i)).Visible = msoFalse
    Next i
    On Error GoTo 0
End Sub
'=============================================
Public sub Limpiar_zona()
    '========================
        thisWorkbook.Sheets("vista_FM").Range("BW49:EY147").Clear
    '========================
End sub
Public sub Limpiar_zona_2()
    '========================
        thisWorkbook.Sheets("vista_FM").Range("JV70:ML191").Clear
    '========================
End sub
'===============================================
Public Sub Limpiar_zona_SIF()
    Dim ws As Worksheet
    Dim opcion As String

    Set ws = ThisWorkbook.Sheets("vista_S_IN")

    opcion = InputBox("¿Qué zona deseas limpiar?" & vbCrLf & vbCrLf & _
                      "1 = Vista SUPERIOR" & vbCrLf & _
                      "2 = Vista INFERIOR" & vbCrLf & _
                      "3 = AMBAS", _
                      "Limpiar zona")

    'Si el usuario cancela o deja vacío
    If Trim(opcion) = "" Then Exit Sub

    Select Case UCase(Trim(opcion))
        Case "1", "SUPERIOR", "S"
            If MsgBox("¿Seguro que deseas limpiar la VISTA SUPERIOR?", _
                      vbYesNo + vbQuestion, "Confirmar") = vbYes Then
                ws.Range("BX51:FF123").Clear
                MsgBox "Vista SUPERIOR limpiada.", vbInformation
            End If

        Case "2", "INFERIOR", "I"
            If MsgBox("¿Seguro que deseas limpiar la VISTA INFERIOR?", _
                      vbYesNo + vbQuestion, "Confirmar") = vbYes Then
                ws.Range("FV52:IX123").Clear
                MsgBox "Vista INFERIOR limpiada.", vbInformation
            End If

        Case "3", "AMBAS", "A"
            If MsgBox("¿Seguro que deseas limpiar AMBAS vistas?", _
                      vbYesNo + vbExclamation, "Confirmar") = vbYes Then
                ws.Range("BX51:FF123").Clear
                ws.Range("FV52:IX123").Clear
                MsgBox "Ambas vistas limpiadas.", vbInformation
            End If

        Case Else
            MsgBox "Opción no válida. Escribe 1, 2 o 3.", vbExclamation
    End Select
End Sub
Public sub Limpiar_zonaSI_2()
    '========================
        thisWorkbook.Sheets("vista_S_IN").Range("JV70:ML191").Clear
    '========================
End sub
'===============================================
Public Sub Limpiar_zona_LP()
    Dim ws As Worksheet
    Dim opcion As String

    Set ws = ThisWorkbook.Sheets("vista_L_PST")

    opcion = InputBox("¿Qué zona deseas limpiar?" & vbCrLf & vbCrLf & _
                      "1 = Vista Posterior" & vbCrLf & _
                      "2 = Vista Lateral" & vbCrLf & _
                      "3 = AMBAS", _
                      "Limpiar zona")

    'Si el usuario cancela o deja vacío
    If Trim(opcion) = "" Then Exit Sub

    Select Case UCase(Trim(opcion))
        Case "1", "POSTERIOR", "S"
            If MsgBox("¿Seguro que deseas limpiar la VISTA POSTERIOR?", _
                      vbYesNo + vbQuestion, "Confirmar") = vbYes Then
                ws.Range("BX48:FA147").Clear
                MsgBox "Vista POSTERIOR limpiada.", vbInformation
            End If
        Case "2", "LATERAL", "I"
            If MsgBox("¿Seguro que deseas limpiar la VISTA LATERAL?", _
                      vbYesNo + vbQuestion, "Confirmar") = vbYes Then
                ws.Range("GL51:IX147").Clear
                MsgBox "Vista LATERAL limpiada.", vbInformation
            End If
        Case "3", "AMBAS", "A"
            If MsgBox("¿Seguro que deseas limpiar AMBAS vistas?", _
                      vbYesNo + vbExclamation, "Confirmar") = vbYes Then
                ws.Range("BX51:FD147").Clear
                ws.Range("GL51:IX147").Clear
                MsgBox "Ambas vistas limpiadas.", vbInformation
            End If
        Case Else
            MsgBox "Opción no válida. Escribe 1, 2 o 3.", vbExclamation
    End Select
End Sub
Public sub Limpiar_zonaLP_2()
    '========================
        thisWorkbook.Sheets("vista_L_PST").Range("JV70:ML191").Clear
    '========================
End sub